VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.ocx"
Begin VB.Form TelaContratos 
   Caption         =   "Tabela de Contratos"
   ClientHeight    =   10950
   ClientLeft      =   60
   ClientTop       =   1245
   ClientWidth     =   13245
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   10950
   ScaleWidth      =   13245
   WindowState     =   2  'Maximized
   Begin MSAdodcLib.Adodc DatLC 
      Height          =   375
      Left            =   240
      Top             =   8280
      Visible         =   0   'False
      Width           =   1215
      _ExtentX        =   2143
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
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   375
      Left            =   240
      Top             =   8880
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
   Begin Threed.SSPanel PanContratos 
      Height          =   10365
      Left            =   1440
      TabIndex        =   32
      Top             =   480
      Visible         =   0   'False
      Width           =   10095
      _Version        =   65536
      _ExtentX        =   17806
      _ExtentY        =   18283
      _StockProps     =   15
      Caption         =   " Cadastro de Contratos"
      ForeColor       =   16711680
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Begin MSAdodcLib.Adodc DatCNAE 
         Height          =   330
         Left            =   6600
         Top             =   9960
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
         Caption         =   "DatCNAE"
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
      Begin VB.CommandButton CmdCancelar 
         Caption         =   "&Retornar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   9000
         TabIndex        =   23
         Top             =   9960
         Width           =   975
      End
      Begin MSAdodcLib.Adodc DatIdentificador 
         Height          =   330
         Left            =   4080
         Top             =   9960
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
         Caption         =   "DatIdentificador"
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
      Begin VB.CommandButton CmdConfirmar 
         Caption         =   "&Confirmar"
         Default         =   -1  'True
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7920
         TabIndex        =   22
         Top             =   9960
         Width           =   975
      End
      Begin MSAdodcLib.Adodc DatFornecedor 
         Height          =   330
         Left            =   1440
         Top             =   9960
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
      Begin MSAdodcLib.Adodc DatGestor 
         Height          =   330
         Left            =   120
         Top             =   9960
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
         Caption         =   "Gestor"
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
      Begin MSAdodcLib.Adodc DatDiretor 
         Height          =   330
         Left            =   2760
         Top             =   9960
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
      Begin TabDlg.SSTab ssDadosContrato 
         Height          =   9555
         Left            =   120
         TabIndex        =   37
         Top             =   360
         Width           =   9855
         _ExtentX        =   17383
         _ExtentY        =   16854
         _Version        =   393216
         Tabs            =   5
         TabsPerRow      =   5
         TabHeight       =   520
         BackColor       =   14737632
         TabCaption(0)   =   "Dados do Contrato"
         TabPicture(0)   =   "TelaContratos.frx":0000
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Label15"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "LblInicio"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "LblFim"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "LblPcr"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "lblAdm"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "Label12"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "lblDiaFechamento"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "lblDataBaseReajuste"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "lblClausulaRenovacao"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "lblDiretorResponsavel"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "lblTipoContrato"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).Control(11)=   "lblAreaAtuacao"
         Tab(0).Control(11).Enabled=   0   'False
         Tab(0).Control(12)=   "lblValorGlobal"
         Tab(0).Control(12).Enabled=   0   'False
         Tab(0).Control(13)=   "Label8"
         Tab(0).Control(13).Enabled=   0   'False
         Tab(0).Control(14)=   "LblContrato"
         Tab(0).Control(14).Enabled=   0   'False
         Tab(0).Control(15)=   "LblProposta"
         Tab(0).Control(15).Enabled=   0   'False
         Tab(0).Control(16)=   "Label3"
         Tab(0).Control(16).Enabled=   0   'False
         Tab(0).Control(17)=   "LblNomeFantasia"
         Tab(0).Control(17).Enabled=   0   'False
         Tab(0).Control(18)=   "Label1"
         Tab(0).Control(18).Enabled=   0   'False
         Tab(0).Control(19)=   "Label5"
         Tab(0).Control(19).Enabled=   0   'False
         Tab(0).Control(20)=   "lblGerenteContrato"
         Tab(0).Control(20).Enabled=   0   'False
         Tab(0).Control(21)=   "LblFilial"
         Tab(0).Control(21).Enabled=   0   'False
         Tab(0).Control(22)=   "LblGarantia"
         Tab(0).Control(22).Enabled=   0   'False
         Tab(0).Control(23)=   "LblCNAE"
         Tab(0).Control(23).Enabled=   0   'False
         Tab(0).Control(24)=   "LblPrefeituraEmissao"
         Tab(0).Control(24).Enabled=   0   'False
         Tab(0).Control(25)=   "LblLocalPrestacaoServico"
         Tab(0).Control(25).Enabled=   0   'False
         Tab(0).Control(26)=   "LblISSDevido"
         Tab(0).Control(26).Enabled=   0   'False
         Tab(0).Control(27)=   "LblTextoNF"
         Tab(0).Control(27).Enabled=   0   'False
         Tab(0).Control(28)=   "LblPrazoEmissaoNF"
         Tab(0).Control(28).Enabled=   0   'False
         Tab(0).Control(29)=   "lblAcumulador"
         Tab(0).Control(29).Enabled=   0   'False
         Tab(0).Control(30)=   "CboCNAE"
         Tab(0).Control(30).Enabled=   0   'False
         Tab(0).Control(31)=   "CboFilial"
         Tab(0).Control(31).Enabled=   0   'False
         Tab(0).Control(32)=   "DtpInicio"
         Tab(0).Control(32).Enabled=   0   'False
         Tab(0).Control(33)=   "DtpFim"
         Tab(0).Control(33).Enabled=   0   'False
         Tab(0).Control(34)=   "CmdLimparCR"
         Tab(0).Control(34).Enabled=   0   'False
         Tab(0).Control(35)=   "CboPcr"
         Tab(0).Control(35).Enabled=   0   'False
         Tab(0).Control(36)=   "MskPcr"
         Tab(0).Control(36).Enabled=   0   'False
         Tab(0).Control(37)=   "dtpBaseReajuste"
         Tab(0).Control(37).Enabled=   0   'False
         Tab(0).Control(38)=   "CboGerente"
         Tab(0).Control(38).Enabled=   0   'False
         Tab(0).Control(39)=   "CboFornecedor"
         Tab(0).Control(39).Enabled=   0   'False
         Tab(0).Control(40)=   "CboGestor"
         Tab(0).Control(40).Enabled=   0   'False
         Tab(0).Control(41)=   "TxtPalavraChave"
         Tab(0).Control(41).Enabled=   0   'False
         Tab(0).Control(42)=   "txtAdm"
         Tab(0).Control(42).Enabled=   0   'False
         Tab(0).Control(43)=   "txtIdentificacao"
         Tab(0).Control(43).Enabled=   0   'False
         Tab(0).Control(44)=   "CboDiaFechamento"
         Tab(0).Control(44).Enabled=   0   'False
         Tab(0).Control(45)=   "CboClausulaRenovacao"
         Tab(0).Control(45).Enabled=   0   'False
         Tab(0).Control(46)=   "CboTipoContrato"
         Tab(0).Control(46).Enabled=   0   'False
         Tab(0).Control(47)=   "CboAreaAtuacao"
         Tab(0).Control(47).Enabled=   0   'False
         Tab(0).Control(48)=   "TxtContrato"
         Tab(0).Control(48).Enabled=   0   'False
         Tab(0).Control(49)=   "TxtProposta"
         Tab(0).Control(49).Enabled=   0   'False
         Tab(0).Control(50)=   "TxtDescricao"
         Tab(0).Control(50).Enabled=   0   'False
         Tab(0).Control(51)=   "txtValor"
         Tab(0).Control(51).Enabled=   0   'False
         Tab(0).Control(52)=   "txtPercentualLucro"
         Tab(0).Control(52).Enabled=   0   'False
         Tab(0).Control(53)=   "TxtPercentualGarantia"
         Tab(0).Control(53).Enabled=   0   'False
         Tab(0).Control(54)=   "TxtPrefeituraEmissao"
         Tab(0).Control(54).Enabled=   0   'False
         Tab(0).Control(55)=   "TxtLocalPrestacaoServico"
         Tab(0).Control(55).Enabled=   0   'False
         Tab(0).Control(56)=   "TxtISSDevido"
         Tab(0).Control(56).Enabled=   0   'False
         Tab(0).Control(57)=   "TxtTextoNF"
         Tab(0).Control(57).Enabled=   0   'False
         Tab(0).Control(58)=   "framePrazoEmissaoNF"
         Tab(0).Control(58).Enabled=   0   'False
         Tab(0).Control(59)=   "TxtPrazoEmissaoNF"
         Tab(0).Control(59).Enabled=   0   'False
         Tab(0).Control(60)=   "txtAcumulador"
         Tab(0).Control(60).Enabled=   0   'False
         Tab(0).ControlCount=   61
         TabCaption(1)   =   "Aditivos"
         TabPicture(1)   =   "TelaContratos.frx":001C
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Label11"
         Tab(1).Control(1)=   "Label7"
         Tab(1).Control(2)=   "Label10"
         Tab(1).Control(3)=   "Label9"
         Tab(1).Control(4)=   "lblTipoAditivo"
         Tab(1).Control(5)=   "dtpInicioAditivo"
         Tab(1).Control(6)=   "dtpFimAditivo"
         Tab(1).Control(7)=   "tdbgAditivo"
         Tab(1).Control(8)=   "txtNumero"
         Tab(1).Control(9)=   "txtValorAditivo"
         Tab(1).Control(10)=   "optPrazoValor"
         Tab(1).Control(11)=   "optValor"
         Tab(1).Control(12)=   "optPrazo"
         Tab(1).Control(13)=   "CmdInsereAditivo"
         Tab(1).Control(14)=   "CmdExcluiAditivo"
         Tab(1).ControlCount=   15
         TabCaption(2)   =   "Reajustes"
         TabPicture(2)   =   "TelaContratos.frx":0038
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "lblReajusteAcumulado"
         Tab(2).Control(1)=   "Label6"
         Tab(2).Control(2)=   "lblDataReajuste"
         Tab(2).Control(3)=   "lblReajuste"
         Tab(2).Control(4)=   "dtpDataReajuste"
         Tab(2).Control(5)=   "tdbgReajustes"
         Tab(2).Control(6)=   "CmdExcluirReajuste"
         Tab(2).Control(7)=   "CmdInserirReajuste"
         Tab(2).Control(8)=   "txtReajuste"
         Tab(2).ControlCount=   9
         TabCaption(3)   =   "Outros"
         TabPicture(3)   =   "TelaContratos.frx":0054
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "Frame4"
         Tab(3).Control(1)=   "Frame2"
         Tab(3).Control(2)=   "Frame1"
         Tab(3).ControlCount=   3
         TabCaption(4)   =   "Impostos"
         TabPicture(4)   =   "TelaContratos.frx":0070
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "Frame3"
         Tab(4).Control(1)=   "Frame5"
         Tab(4).Control(2)=   "Frame6"
         Tab(4).Control(3)=   "Frame7"
         Tab(4).Control(4)=   "Frame8"
         Tab(4).Control(5)=   "Frame9"
         Tab(4).ControlCount=   6
         Begin VB.TextBox txtAcumulador 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   1
            EndProperty
            Height          =   315
            Left            =   6720
            MaxLength       =   20
            TabIndex        =   160
            Top             =   8880
            Width           =   975
         End
         Begin VB.TextBox TxtPrazoEmissaoNF 
            Height          =   435
            Left            =   2040
            MaxLength       =   6
            TabIndex        =   156
            Top             =   8880
            Width           =   495
         End
         Begin VB.Frame framePrazoEmissaoNF 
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
            Left            =   2640
            TabIndex        =   153
            Top             =   8760
            Width           =   2055
            Begin VB.OptionButton OptPrazoEmissaoF 
               Caption         =   "Fixo"
               Height          =   375
               Left            =   1080
               TabIndex        =   155
               Top             =   120
               Width           =   855
            End
            Begin VB.OptionButton OptPrazoEmissaoU 
               Caption         =   "Úteis"
               Height          =   375
               Left            =   120
               TabIndex        =   154
               Top             =   120
               Width           =   855
            End
         End
         Begin VB.TextBox TxtTextoNF 
            Height          =   780
            Left            =   2040
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   152
            Top             =   2880
            Width           =   7575
         End
         Begin VB.TextBox TxtISSDevido 
            Height          =   315
            Left            =   2040
            MaxLength       =   25
            TabIndex        =   150
            Top             =   2520
            Width           =   2655
         End
         Begin VB.TextBox TxtLocalPrestacaoServico 
            Height          =   405
            Left            =   2040
            MaxLength       =   25
            TabIndex        =   148
            Top             =   2040
            Width           =   3615
         End
         Begin VB.TextBox TxtPrefeituraEmissao 
            Height          =   405
            Left            =   2040
            MaxLength       =   25
            TabIndex        =   146
            Top             =   1560
            Width           =   3615
         End
         Begin VB.TextBox TxtPercentualGarantia 
            Height          =   315
            Left            =   2040
            MaxLength       =   6
            TabIndex        =   141
            Top             =   7680
            Width           =   975
         End
         Begin VB.Frame Frame9 
            Caption         =   "IRPJ"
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
            Left            =   -74880
            TabIndex        =   137
            Top             =   5160
            Width           =   9615
            Begin VB.OptionButton OptComRetencaoIRPJ 
               Caption         =   "Com Retenção"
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
               Left            =   5400
               TabIndex        =   20
               Top             =   360
               Width           =   1695
            End
            Begin VB.OptionButton OptSemRetencaoIRPJ 
               Caption         =   "Sem Retenção"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Left            =   3480
               TabIndex        =   19
               Top             =   360
               Width           =   1575
            End
            Begin VB.TextBox TxtIRPJ 
               Height          =   315
               Left            =   1920
               MaxLength       =   6
               TabIndex        =   21
               Top             =   240
               Width           =   915
            End
            Begin VB.Label Label28 
               Alignment       =   1  'Right Justify
               Caption         =   "Percentual Devido:"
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
               TabIndex        =   138
               Top             =   240
               Width           =   1695
            End
         End
         Begin VB.Frame Frame8 
            Caption         =   "CSLL"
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
            Left            =   -74880
            TabIndex        =   135
            Top             =   4320
            Width           =   9615
            Begin VB.OptionButton OptComRetencaoCSLL 
               Caption         =   "Com Retenção"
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
               Left            =   5400
               TabIndex        =   18
               Top             =   360
               Width           =   1575
            End
            Begin VB.OptionButton OptSemRetencaoCSLL 
               Caption         =   "Sem Retenção"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Left            =   3480
               TabIndex        =   17
               Top             =   360
               Width           =   1575
            End
            Begin VB.TextBox TxtCSLL 
               Height          =   315
               Left            =   1920
               MaxLength       =   6
               TabIndex        =   16
               Top             =   240
               Width           =   915
            End
            Begin VB.Label Label25 
               Alignment       =   1  'Right Justify
               Caption         =   "Percentual Devido:"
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
               TabIndex        =   136
               Top             =   240
               Width           =   1695
            End
         End
         Begin VB.Frame Frame7 
            Caption         =   "COFINS"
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
            Left            =   -74880
            TabIndex        =   14
            Top             =   3480
            Width           =   9615
            Begin VB.OptionButton OptComRetencaoCOFINS 
               Caption         =   "Com Retenção"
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
               Left            =   5400
               TabIndex        =   15
               Top             =   360
               Width           =   1695
            End
            Begin VB.OptionButton OptSemRetencaoCOFINS 
               Caption         =   "Sem Retenção"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Left            =   3480
               TabIndex        =   134
               Top             =   360
               Width           =   1575
            End
            Begin VB.TextBox TxtCOFINS 
               Height          =   315
               Left            =   1920
               MaxLength       =   6
               TabIndex        =   13
               Top             =   240
               Width           =   915
            End
            Begin VB.Label Label22 
               Alignment       =   1  'Right Justify
               Caption         =   "Percentual Devido:"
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
               TabIndex        =   133
               Top             =   240
               Width           =   1695
            End
         End
         Begin VB.Frame Frame6 
            Caption         =   "PIS"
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
            Left            =   -74880
            TabIndex        =   124
            Top             =   2640
            Width           =   9615
            Begin VB.OptionButton OptComRetencaoPIS 
               Caption         =   "Com Retenção"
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
               Left            =   5400
               TabIndex        =   12
               Top             =   360
               Width           =   1695
            End
            Begin VB.OptionButton OptSemRetencaoPIS 
               Caption         =   "Sem Retenção"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Left            =   3480
               TabIndex        =   11
               Top             =   360
               Width           =   1575
            End
            Begin VB.TextBox TxtPIS 
               Height          =   315
               Left            =   1920
               MaxLength       =   6
               TabIndex        =   10
               Top             =   240
               Width           =   915
            End
            Begin VB.Label Label19 
               Alignment       =   1  'Right Justify
               Caption         =   "Percentual Devido:"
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
               TabIndex        =   132
               Top             =   240
               Width           =   1695
            End
         End
         Begin VB.Frame Frame5 
            Caption         =   "INSS"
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
            Left            =   -74880
            TabIndex        =   123
            Top             =   1800
            Width           =   9615
            Begin VB.OptionButton OptComRetencaoINSS 
               Caption         =   "Com Retenção"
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
               Left            =   5400
               TabIndex        =   9
               Top             =   360
               Width           =   1695
            End
            Begin VB.OptionButton OptSemRetencaoINSS 
               Caption         =   "Sem Retenção"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Left            =   3480
               TabIndex        =   8
               Top             =   360
               Width           =   1575
            End
            Begin VB.TextBox TxtINSS 
               Height          =   315
               Left            =   1920
               MaxLength       =   6
               TabIndex        =   7
               Top             =   240
               Width           =   915
            End
            Begin VB.Label Label16 
               Alignment       =   1  'Right Justify
               Caption         =   "Percentual Devido:"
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
               TabIndex        =   131
               Top             =   240
               Width           =   1695
            End
         End
         Begin VB.Frame Frame3 
            Caption         =   "ISS"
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
            Left            =   -74880
            TabIndex        =   122
            Top             =   480
            Width           =   9615
            Begin VB.TextBox TxtISS 
               Height          =   315
               Left            =   8040
               MaxLength       =   6
               TabIndex        =   5
               Top             =   240
               Width           =   915
            End
            Begin VB.OptionButton OptComRetencao 
               Caption         =   "Com Retenção"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   360
               Left            =   5400
               TabIndex        =   4
               Top             =   240
               Width           =   1695
            End
            Begin VB.OptionButton OptSemRetencao 
               Caption         =   "Sem Retenção"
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
               Left            =   3480
               TabIndex        =   3
               Top             =   240
               Width           =   1695
            End
            Begin MSDataListLib.DataCombo CboLC 
               Bindings        =   "TelaContratos.frx":008C
               Height          =   315
               Left            =   1440
               TabIndex        =   2
               Top             =   240
               Width           =   1575
               _ExtentX        =   2778
               _ExtentY        =   556
               _Version        =   393216
               MatchEntry      =   -1  'True
               Style           =   2
               ListField       =   "leco_tx_item"
               BoundColumn     =   "leco_cd_codigo"
               Text            =   ""
            End
            Begin MSDataListLib.DataCombo CboIdentificador 
               Bindings        =   "TelaContratos.frx":00A0
               Height          =   315
               Left            =   1440
               TabIndex        =   6
               Top             =   600
               Width           =   7125
               _ExtentX        =   12568
               _ExtentY        =   556
               _Version        =   393216
               MatchEntry      =   -1  'True
               Style           =   2
               ListField       =   "descricao"
               BoundColumn     =   "iden_cd_Projeto"
               Text            =   ""
            End
            Begin Threed.SSCommand CmdLimparIdentif 
               Height          =   330
               Left            =   8625
               TabIndex        =   0
               Top             =   600
               Width           =   360
               _Version        =   65536
               _ExtentX        =   635
               _ExtentY        =   582
               _StockProps     =   78
               MouseIcon       =   "TelaContratos.frx":00BF
               Picture         =   "TelaContratos.frx":0511
            End
            Begin VB.Label LblISS 
               Alignment       =   1  'Right Justify
               Caption         =   "ISS(%):"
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
               Left            =   7320
               TabIndex        =   130
               Top             =   300
               Width           =   630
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
               Left            =   240
               TabIndex        =   129
               Top             =   660
               Width           =   1155
            End
            Begin VB.Label Label2 
               Alignment       =   1  'Right Justify
               Caption         =   "Item L.C:"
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
               Left            =   120
               TabIndex        =   128
               Top             =   240
               Width           =   1275
            End
         End
         Begin VB.TextBox txtPercentualLucro 
            Height          =   315
            Left            =   2040
            MaxLength       =   6
            TabIndex        =   82
            Top             =   7320
            Width           =   975
         End
         Begin VB.TextBox txtValor 
            Height          =   315
            Left            =   2040
            MaxLength       =   20
            TabIndex        =   81
            Top             =   6945
            Width           =   2760
         End
         Begin VB.TextBox TxtDescricao 
            Height          =   780
            Left            =   2040
            MaxLength       =   255
            MultiLine       =   -1  'True
            TabIndex        =   80
            Top             =   4920
            Width           =   7575
         End
         Begin VB.TextBox TxtProposta 
            Height          =   315
            Left            =   6120
            MaxLength       =   15
            TabIndex        =   79
            Top             =   4140
            Width           =   1785
         End
         Begin VB.TextBox TxtContrato 
            Height          =   315
            Left            =   2040
            MaxLength       =   25
            TabIndex        =   78
            Top             =   4140
            Width           =   2655
         End
         Begin VB.CommandButton CmdExcluiAditivo 
            Caption         =   "E&xcluir"
            Height          =   330
            Left            =   -66720
            TabIndex        =   77
            Top             =   2700
            Width           =   1080
         End
         Begin VB.CommandButton CmdInsereAditivo 
            Caption         =   "I&nserir"
            Height          =   330
            Left            =   -66720
            TabIndex        =   76
            Top             =   2340
            Width           =   1080
         End
         Begin VB.OptionButton optPrazo 
            Caption         =   "Prazo"
            Height          =   255
            Left            =   -73320
            TabIndex        =   75
            Top             =   1140
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optValor 
            Caption         =   "Valor"
            Height          =   255
            Left            =   -72360
            TabIndex        =   74
            Top             =   1140
            Width           =   975
         End
         Begin VB.OptionButton optPrazoValor 
            Caption         =   "Prazo e Valor"
            Height          =   255
            Left            =   -71400
            TabIndex        =   73
            Top             =   1140
            Width           =   2055
         End
         Begin VB.TextBox txtValorAditivo 
            Height          =   315
            Left            =   -73320
            MaxLength       =   20
            TabIndex        =   72
            Top             =   1500
            Width           =   1800
         End
         Begin VB.TextBox txtNumero 
            Height          =   315
            Left            =   -73320
            MaxLength       =   25
            TabIndex        =   70
            Top             =   740
            Width           =   2655
         End
         Begin VB.ComboBox CboAreaAtuacao 
            Height          =   315
            ItemData        =   "TelaContratos.frx":0623
            Left            =   2040
            List            =   "TelaContratos.frx":0633
            Style           =   2  'Dropdown List
            TabIndex        =   69
            Top             =   6555
            Width           =   2775
         End
         Begin VB.ComboBox CboTipoContrato 
            Height          =   315
            ItemData        =   "TelaContratos.frx":0657
            Left            =   6240
            List            =   "TelaContratos.frx":066D
            Style           =   2  'Dropdown List
            TabIndex        =   68
            Top             =   6555
            Width           =   3375
         End
         Begin VB.TextBox txtReajuste 
            Height          =   285
            Left            =   -73600
            TabIndex        =   67
            Top             =   1080
            Width           =   1455
         End
         Begin VB.Frame Frame1 
            Caption         =   "Fiscal"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1680
            Left            =   -74760
            TabIndex        =   60
            Top             =   500
            Width           =   9375
            Begin VB.TextBox txtNomeFiscal 
               Height          =   285
               Left            =   1080
               TabIndex        =   63
               Top             =   360
               Width           =   8055
            End
            Begin VB.TextBox txtEmailFiscal 
               Height          =   285
               Left            =   1080
               TabIndex        =   62
               Top             =   1320
               Width           =   8055
            End
            Begin MSMask.MaskEdBox txtTelefoneFiscal 
               Height          =   375
               Left            =   1080
               TabIndex        =   61
               Top             =   840
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   661
               _Version        =   393216
               MaxLength       =   14
               Mask            =   "(##) ####-####"
               PromptChar      =   "_"
            End
            Begin VB.Label lblNomeFiscal 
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
               Height          =   255
               Left            =   490
               TabIndex        =   66
               Top             =   360
               Width           =   615
            End
            Begin VB.Label lblEmail 
               Caption         =   "E-mail:"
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
               Left            =   480
               TabIndex        =   65
               Top             =   1320
               Width           =   735
            End
            Begin VB.Label lblTelefoneFiscal 
               Caption         =   "Telefone:"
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
               TabIndex        =   64
               Top             =   840
               Width           =   975
            End
         End
         Begin VB.Frame Frame2 
            Caption         =   "Preposto"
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
            Left            =   -74760
            TabIndex        =   53
            Top             =   2280
            Width           =   9375
            Begin VB.TextBox txtEmailPreposto 
               Height          =   285
               Left            =   1080
               TabIndex        =   56
               Top             =   1320
               Width           =   8055
            End
            Begin VB.TextBox txtNomePreposto 
               Height          =   285
               Left            =   1080
               TabIndex        =   55
               Top             =   360
               Width           =   8055
            End
            Begin MSMask.MaskEdBox txtTelefonePreposto 
               Height          =   375
               Left            =   1080
               TabIndex        =   54
               Top             =   840
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   661
               _Version        =   393216
               MaxLength       =   14
               Mask            =   "(##) ####-####"
               PromptChar      =   "_"
            End
            Begin VB.Label lblTelefonePreposto 
               Caption         =   "Telefone:"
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
               TabIndex        =   59
               Top             =   840
               Width           =   975
            End
            Begin VB.Label lblEmailPreposto 
               Caption         =   "E-mail:"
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
               Left            =   480
               TabIndex        =   58
               Top             =   1320
               Width           =   735
            End
            Begin VB.Label lblNomePreposto 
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
               Height          =   255
               Left            =   490
               TabIndex        =   57
               Top             =   360
               Width           =   615
            End
         End
         Begin VB.CommandButton CmdInserirReajuste 
            Caption         =   "Inserir"
            Height          =   375
            Left            =   -71160
            TabIndex        =   51
            Top             =   1440
            Width           =   975
         End
         Begin VB.CommandButton CmdExcluirReajuste 
            Caption         =   "Excluir"
            Height          =   375
            Left            =   -71160
            TabIndex        =   50
            Top             =   1920
            Width           =   975
         End
         Begin VB.ComboBox CboClausulaRenovacao 
            Height          =   315
            ItemData        =   "TelaContratos.frx":06D7
            Left            =   2040
            List            =   "TelaContratos.frx":06E4
            Style           =   2  'Dropdown List
            TabIndex        =   49
            Top             =   8055
            Width           =   975
         End
         Begin VB.ComboBox CboDiaFechamento 
            Height          =   315
            ItemData        =   "TelaContratos.frx":06F4
            Left            =   4560
            List            =   "TelaContratos.frx":076A
            Style           =   2  'Dropdown List
            TabIndex        =   48
            Top             =   8055
            Width           =   735
         End
         Begin VB.TextBox txtIdentificacao 
            Height          =   315
            Left            =   2040
            MaxLength       =   20
            TabIndex        =   47
            Top             =   480
            Width           =   2655
         End
         Begin VB.TextBox txtAdm 
            Height          =   315
            Left            =   4560
            MaxLength       =   6
            TabIndex        =   46
            Top             =   7320
            Width           =   975
         End
         Begin VB.Frame Frame4 
            Caption         =   "Gerente"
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
            Left            =   -74760
            TabIndex        =   39
            Top             =   4080
            Width           =   9375
            Begin VB.TextBox txtNomeGerente 
               Height          =   285
               Left            =   1080
               TabIndex        =   41
               Top             =   360
               Width           =   8055
            End
            Begin VB.TextBox txtEmailGerente 
               Height          =   285
               Left            =   1080
               TabIndex        =   40
               Top             =   1320
               Width           =   8055
            End
            Begin MSMask.MaskEdBox txtTelefoneGerente 
               Height          =   375
               Left            =   1080
               TabIndex        =   42
               Top             =   840
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   661
               _Version        =   393216
               MaxLength       =   14
               Mask            =   "(##) ####-####"
               PromptChar      =   "_"
            End
            Begin VB.Label Label4 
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
               Height          =   255
               Left            =   490
               TabIndex        =   45
               Top             =   360
               Width           =   615
            End
            Begin VB.Label Label13 
               Caption         =   "E-mail:"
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
               Left            =   480
               TabIndex        =   44
               Top             =   1320
               Width           =   735
            End
            Begin VB.Label Label14 
               Caption         =   "Telefone:"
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
               TabIndex        =   43
               Top             =   840
               Width           =   975
            End
         End
         Begin VB.TextBox TxtPalavraChave 
            Height          =   315
            Left            =   2040
            MaxLength       =   25
            TabIndex        =   38
            Top             =   8430
            Width           =   7575
         End
         Begin TrueDBGrid70.TDBGrid tdbgReajustes 
            Height          =   3135
            Left            =   -74760
            TabIndex        =   52
            Top             =   1440
            Width           =   3540
            _ExtentX        =   6244
            _ExtentY        =   5530
            _LayoutType     =   4
            _RowHeight      =   -2147483647
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Data"
            Columns(0).DataField=   ""
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Reajuste"
            Columns(1).DataField=   ""
            Columns(1).NumberFormat=   "Standard"
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   2
            Splits(0)._UserFlags=   0
            Splits(0).RecordSelectorWidth=   688
            Splits(0).DividerColor=   14215660
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=2"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
            Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=516"
            Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(6)=   "Column(1).Width=2725"
            Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=2646"
            Splits(0)._ColumnProps(9)=   "Column(1)._ColStyle=514"
            Splits(0)._ColumnProps(10)=   "Column(1).Order=2"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   3
            PrintInfos(0).Name=   "piInternal 0"
            PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageHeaderHeight=   0
            PrintInfos(0).PageFooterHeight=   0
            PrintInfos.Count=   1
            DataMode        =   4
            DefColWidth     =   0
            HeadLines       =   1
            FootLines       =   1
            MultipleLines   =   0
            CellTipsWidth   =   0
            DeadAreaBackColor=   14215660
            RowDividerColor =   14215660
            RowSubDividerColor=   14215660
            DirectionAfterEnter=   1
            MaxRows         =   250000
            _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
            _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
            _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
            _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
            _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
            _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
            _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
            _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
            _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
            _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
            _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
            _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
            _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
            _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
            _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
            _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1"
            _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
            _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
            _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
            _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
            _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
            _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
            _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
            _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
            _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
            _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
            _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
            _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13"
            _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.alignment=2"
            _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
            _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
            _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=1"
            _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14,.alignment=2"
            _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
            _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17,.alignment=1"
            _StyleDefs(44)  =   "Named:id=33:Normal"
            _StyleDefs(45)  =   ":id=33,.parent=0"
            _StyleDefs(46)  =   "Named:id=34:Heading"
            _StyleDefs(47)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(48)  =   ":id=34,.wraptext=-1"
            _StyleDefs(49)  =   "Named:id=35:Footing"
            _StyleDefs(50)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(51)  =   "Named:id=36:Selected"
            _StyleDefs(52)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(53)  =   "Named:id=37:Caption"
            _StyleDefs(54)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(55)  =   "Named:id=38:HighlightRow"
            _StyleDefs(56)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(57)  =   "Named:id=39:EvenRow"
            _StyleDefs(58)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(59)  =   "Named:id=40:OddRow"
            _StyleDefs(60)  =   ":id=40,.parent=33"
            _StyleDefs(61)  =   "Named:id=41:RecordSelector"
            _StyleDefs(62)  =   ":id=41,.parent=34"
            _StyleDefs(63)  =   "Named:id=42:FilterBar"
            _StyleDefs(64)  =   ":id=42,.parent=33"
         End
         Begin TrueDBGrid70.TDBGrid tdbgAditivo 
            Height          =   3075
            Left            =   -74880
            TabIndex        =   71
            Top             =   2280
            Width           =   8055
            _ExtentX        =   14208
            _ExtentY        =   5424
            _LayoutType     =   4
            _RowHeight      =   -2147483647
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Número"
            Columns(0).DataField=   ""
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Tipo Aditivo"
            Columns(1).DataField=   ""
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(2)._VlistStyle=   0
            Columns(2)._MaxComboItems=   5
            Columns(2).Caption=   "Tipo Aditivo"
            Columns(2).DataField=   ""
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   0
            Columns(3)._MaxComboItems=   5
            Columns(3).Caption=   "Valor Aditivo"
            Columns(3).DataField=   ""
            Columns(3).NumberFormat=   "Standard"
            Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(4)._VlistStyle=   0
            Columns(4)._MaxComboItems=   5
            Columns(4).Caption=   "Início"
            Columns(4).DataField=   ""
            Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(5)._VlistStyle=   0
            Columns(5)._MaxComboItems=   5
            Columns(5).Caption=   "Término"
            Columns(5).DataField=   ""
            Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   6
            Splits(0)._UserFlags=   0
            Splits(0).RecordSelectorWidth=   503
            Splits(0).DividerColor=   13160660
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=6"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
            Splits(0)._ColumnProps(4)=   "Column(0)._ColStyle=516"
            Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(6)=   "Column(1).Width=2725"
            Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=2646"
            Splits(0)._ColumnProps(9)=   "Column(1)._ColStyle=516"
            Splits(0)._ColumnProps(10)=   "Column(1).Visible=0"
            Splits(0)._ColumnProps(11)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(12)=   "Column(2).Width=2725"
            Splits(0)._ColumnProps(13)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(14)=   "Column(2)._WidthInPix=2646"
            Splits(0)._ColumnProps(15)=   "Column(2)._ColStyle=516"
            Splits(0)._ColumnProps(16)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(17)=   "Column(3).Width=2725"
            Splits(0)._ColumnProps(18)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(19)=   "Column(3)._WidthInPix=2646"
            Splits(0)._ColumnProps(20)=   "Column(3)._ColStyle=514"
            Splits(0)._ColumnProps(21)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(22)=   "Column(4).Width=2725"
            Splits(0)._ColumnProps(23)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(24)=   "Column(4)._WidthInPix=2646"
            Splits(0)._ColumnProps(25)=   "Column(4)._ColStyle=516"
            Splits(0)._ColumnProps(26)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(27)=   "Column(5).Width=2725"
            Splits(0)._ColumnProps(28)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(29)=   "Column(5)._WidthInPix=2646"
            Splits(0)._ColumnProps(30)=   "Column(5)._ColStyle=516"
            Splits(0)._ColumnProps(31)=   "Column(5).Order=6"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   3
            PrintInfos(0).Name=   "piInternal 0"
            PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageHeaderHeight=   0
            PrintInfos(0).PageFooterHeight=   0
            PrintInfos.Count=   1
            AllowUpdate     =   0   'False
            DataMode        =   4
            DefColWidth     =   0
            HeadLines       =   1
            FootLines       =   1
            MultipleLines   =   0
            CellTipsWidth   =   0
            DeadAreaBackColor=   13160660
            RowDividerColor =   13160660
            RowSubDividerColor=   13160660
            DirectionAfterEnter=   1
            MaxRows         =   250000
            _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
            _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
            _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
            _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
            _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
            _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
            _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
            _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
            _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
            _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
            _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
            _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
            _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
            _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
            _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
            _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1"
            _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
            _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
            _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
            _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
            _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
            _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
            _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
            _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
            _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
            _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
            _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
            _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=58,.parent=13"
            _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=55,.parent=14,.alignment=2"
            _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=56,.parent=15"
            _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=57,.parent=17"
            _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=28,.parent=13"
            _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=14,.alignment=2"
            _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=15"
            _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=17"
            _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=32,.parent=13"
            _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=14,.alignment=2"
            _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=15"
            _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=17"
            _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=46,.parent=13,.alignment=1"
            _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=43,.parent=14,.alignment=2"
            _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=44,.parent=15"
            _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=45,.parent=17"
            _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=50,.parent=13"
            _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=47,.parent=14,.alignment=2"
            _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=48,.parent=15"
            _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=49,.parent=17"
            _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=54,.parent=13"
            _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=51,.parent=14,.alignment=2"
            _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=52,.parent=15"
            _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=53,.parent=17"
            _StyleDefs(60)  =   "Named:id=33:Normal"
            _StyleDefs(61)  =   ":id=33,.parent=0"
            _StyleDefs(62)  =   "Named:id=34:Heading"
            _StyleDefs(63)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(64)  =   ":id=34,.wraptext=-1"
            _StyleDefs(65)  =   "Named:id=35:Footing"
            _StyleDefs(66)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(67)  =   "Named:id=36:Selected"
            _StyleDefs(68)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(69)  =   "Named:id=37:Caption"
            _StyleDefs(70)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(71)  =   "Named:id=38:HighlightRow"
            _StyleDefs(72)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(73)  =   "Named:id=39:EvenRow"
            _StyleDefs(74)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(75)  =   "Named:id=40:OddRow"
            _StyleDefs(76)  =   ":id=40,.parent=33"
            _StyleDefs(77)  =   "Named:id=41:RecordSelector"
            _StyleDefs(78)  =   ":id=41,.parent=34"
            _StyleDefs(79)  =   "Named:id=42:FilterBar"
            _StyleDefs(80)  =   ":id=42,.parent=33"
         End
         Begin MSDataListLib.DataCombo CboGestor 
            Bindings        =   "TelaContratos.frx":07E8
            Height          =   315
            Left            =   2040
            TabIndex        =   83
            Top             =   5775
            Width           =   7575
            _ExtentX        =   13361
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "func_tx_nome"
            BoundColumn     =   "func_cd_operador"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo CboFornecedor 
            Bindings        =   "TelaContratos.frx":0800
            Height          =   330
            Left            =   2040
            TabIndex        =   84
            Top             =   4500
            Width           =   7575
            _ExtentX        =   13361
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "DESC_FORNCLIENTE"
            BoundColumn     =   "focl_cd_forncli"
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
         Begin MSComCtl2.DTPicker dtpFimAditivo 
            Height          =   315
            Left            =   -71400
            TabIndex        =   85
            Top             =   1920
            Width           =   1545
            _ExtentX        =   2725
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   61472769
            CurrentDate     =   37603
         End
         Begin MSComCtl2.DTPicker dtpInicioAditivo 
            Height          =   315
            Left            =   -73320
            TabIndex        =   86
            Top             =   1920
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   61472769
            CurrentDate     =   37603
         End
         Begin MSDataListLib.DataCombo CboGerente 
            Bindings        =   "TelaContratos.frx":081C
            Height          =   315
            Left            =   2040
            TabIndex        =   87
            Top             =   6180
            Width           =   7575
            _ExtentX        =   13361
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "func_tx_nome"
            BoundColumn     =   "func_cd_operador"
            Text            =   ""
         End
         Begin MSComCtl2.DTPicker dtpDataReajuste 
            Height          =   315
            Left            =   -73600
            TabIndex        =   88
            Top             =   600
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   61472769
            CurrentDate     =   37603
         End
         Begin MSComCtl2.DTPicker dtpBaseReajuste 
            Height          =   315
            Left            =   8160
            TabIndex        =   89
            Top             =   7335
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   61472769
            CurrentDate     =   37603
         End
         Begin MSMask.MaskEdBox MskPcr 
            Height          =   330
            Left            =   2040
            TabIndex        =   90
            Top             =   3735
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   20
            PromptChar      =   " "
         End
         Begin MSDataListLib.DataCombo CboPcr 
            Bindings        =   "TelaContratos.frx":0835
            Height          =   330
            Left            =   3000
            TabIndex        =   91
            Top             =   3735
            Width           =   6195
            _ExtentX        =   10927
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "cere_cd_Estruturado"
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
         Begin Threed.SSCommand CmdLimparCR 
            Height          =   330
            Left            =   9240
            TabIndex        =   92
            Top             =   3735
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "TelaContratos.frx":084A
            Picture         =   "TelaContratos.frx":0C9C
         End
         Begin MSComCtl2.DTPicker DtpFim 
            Height          =   315
            Left            =   8160
            TabIndex        =   93
            Top             =   8070
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   61472769
            CurrentDate     =   37603
         End
         Begin MSComCtl2.DTPicker DtpInicio 
            Height          =   315
            Left            =   6120
            TabIndex        =   94
            Top             =   8070
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   61472769
            CurrentDate     =   37603
         End
         Begin MSDataListLib.DataCombo CboFilial 
            Bindings        =   "TelaContratos.frx":0DAE
            Height          =   315
            Left            =   2040
            TabIndex        =   139
            Top             =   840
            Width           =   7575
            _ExtentX        =   13361
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "empr_tx_Fantasia"
            BoundColumn     =   "empr_cd_Empresa"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo CboCNAE 
            Bindings        =   "TelaContratos.frx":0DC6
            Height          =   315
            Left            =   2040
            TabIndex        =   143
            Top             =   1200
            Width           =   7575
            _ExtentX        =   13361
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "COMBOSubClasse"
            BoundColumn     =   "cnsc_cd_CnaeSubClasse"
            Text            =   ""
         End
         Begin VB.Label lblAcumulador 
            Alignment       =   1  'Right Justify
            Caption         =   "Acumulador:"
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
            Left            =   5160
            TabIndex        =   159
            Top             =   8880
            Width           =   1515
         End
         Begin VB.Label LblPrazoEmissaoNF 
            Alignment       =   1  'Right Justify
            Caption         =   "Prazo Para Emissão da NF:"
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
            TabIndex        =   157
            Top             =   8880
            Width           =   1875
         End
         Begin VB.Label LblTextoNF 
            Alignment       =   1  'Right Justify
            Caption         =   "Texto Para NF:"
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
            TabIndex        =   151
            Top             =   2880
            Width           =   1755
         End
         Begin VB.Label LblISSDevido 
            Alignment       =   1  'Right Justify
            Caption         =   "ISS Devido Para:"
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
            Left            =   480
            TabIndex        =   149
            Top             =   2520
            Width           =   1515
         End
         Begin VB.Label LblLocalPrestacaoServico 
            Alignment       =   1  'Right Justify
            Caption         =   "Local da Prestação do Serviço:"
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
            TabIndex        =   147
            Top             =   2040
            Width           =   1875
         End
         Begin VB.Label LblPrefeituraEmissao 
            Alignment       =   1  'Right Justify
            Caption         =   "Prefeitura de Emissão:"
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
            TabIndex        =   145
            Top             =   1560
            Width           =   1875
         End
         Begin VB.Label LblCNAE 
            Alignment       =   1  'Right Justify
            Caption         =   "CNAE:"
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
            Left            =   480
            TabIndex        =   144
            Top             =   1200
            Width           =   1515
         End
         Begin VB.Label LblGarantia 
            Caption         =   "% Garantia Contrato:"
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
            TabIndex        =   142
            Top             =   7680
            Width           =   1935
         End
         Begin VB.Label LblFilial 
            Alignment       =   1  'Right Justify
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
            Height          =   255
            Left            =   480
            TabIndex        =   140
            Top             =   840
            Width           =   1515
         End
         Begin VB.Label lblGerenteContrato 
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
            Height          =   315
            Left            =   1200
            TabIndex        =   127
            Top             =   5805
            Width           =   795
         End
         Begin VB.Label Label5 
            Caption         =   "% Lucro:"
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
            Left            =   1200
            TabIndex        =   126
            Top             =   7335
            Width           =   855
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Valor Contrato:"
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
            TabIndex        =   125
            Top             =   6945
            Width           =   1755
         End
         Begin VB.Label LblNomeFantasia 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   1260
            TabIndex        =   121
            Top             =   4515
            Width           =   735
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            Caption         =   "Descrição:"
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
            Left            =   1080
            TabIndex        =   120
            Top             =   4965
            Width           =   915
         End
         Begin VB.Label LblProposta 
            Alignment       =   1  'Right Justify
            Caption         =   "Nº Proposta:"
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
            Left            =   4845
            TabIndex        =   119
            Top             =   4140
            Width           =   1200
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
            Height          =   255
            Left            =   1080
            TabIndex        =   118
            Top             =   4140
            Width           =   915
         End
         Begin VB.Label lblTipoAditivo 
            Caption         =   "Tipo de Aditivo:"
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
            Left            =   -74730
            TabIndex        =   117
            Top             =   1140
            Width           =   1455
         End
         Begin VB.Label Label9 
            Caption         =   "Valor Aditivo:"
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
            Left            =   -74520
            TabIndex        =   116
            Top             =   1530
            Width           =   1155
         End
         Begin VB.Label Label10 
            Caption         =   "Prazo:"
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
            Left            =   -73920
            TabIndex        =   115
            Top             =   1920
            Width           =   915
         End
         Begin VB.Label Label7 
            Alignment       =   2  'Center
            BackColor       =   &H00E0E0E0&
            BackStyle       =   0  'Transparent
            Caption         =   "a"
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
            Left            =   -71835
            TabIndex        =   114
            Top             =   1965
            Width           =   330
         End
         Begin VB.Label Label8 
            Caption         =   "Valor Global:"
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
            Left            =   6765
            TabIndex        =   113
            Top             =   6945
            Width           =   1155
         End
         Begin VB.Label lblValorGlobal 
            Alignment       =   1  'Right Justify
            Caption         =   "0,00"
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
            Left            =   7920
            TabIndex        =   112
            Top             =   6945
            Width           =   1695
         End
         Begin VB.Label Label11 
            Caption         =   "Número:"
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
            Left            =   -74100
            TabIndex        =   111
            Top             =   760
            Width           =   735
         End
         Begin VB.Label lblAreaAtuacao 
            Caption         =   "Área Atuação:"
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
            Left            =   765
            TabIndex        =   110
            Top             =   6540
            Width           =   1335
         End
         Begin VB.Label lblTipoContrato 
            Caption         =   "Tipo Contrato:"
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
            Left            =   4920
            TabIndex        =   109
            Top             =   6540
            Width           =   1695
         End
         Begin VB.Label lblDiretorResponsavel 
            Caption         =   "Diretor Responsável:"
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
            Left            =   195
            TabIndex        =   108
            Top             =   6180
            Width           =   1815
         End
         Begin VB.Label lblClausulaRenovacao 
            Caption         =   "Cláusula Renovação:"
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
            Left            =   165
            TabIndex        =   107
            Top             =   8055
            Width           =   1935
         End
         Begin VB.Label lblReajuste 
            Caption         =   "Reajuste(%):"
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
            Left            =   -74760
            TabIndex        =   106
            Top             =   1080
            Width           =   1095
         End
         Begin VB.Label lblDataReajuste 
            Caption         =   "Data:"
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
            Left            =   -74160
            TabIndex        =   105
            Top             =   600
            Width           =   495
         End
         Begin VB.Label lblDataBaseReajuste 
            Caption         =   "Data Base Reajuste:"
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
            Left            =   6285
            TabIndex        =   104
            Top             =   7335
            Width           =   1815
         End
         Begin VB.Label Label6 
            Caption         =   "Reajuste Acumulado:"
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
            Left            =   -74760
            TabIndex        =   103
            Top             =   4920
            Width           =   1935
         End
         Begin VB.Label lblReajusteAcumulado 
            Caption         =   "0,00%"
            Height          =   255
            Left            =   -72720
            TabIndex        =   102
            Top             =   4920
            Width           =   1695
         End
         Begin VB.Label lblDiaFechamento 
            Caption         =   "Dia do Fecha.:"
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
            Left            =   3180
            TabIndex        =   101
            Top             =   8040
            Width           =   1335
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            Caption         =   "Identificação:"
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
            Left            =   480
            TabIndex        =   100
            Top             =   520
            Width           =   1515
         End
         Begin VB.Label lblAdm 
            Caption         =   "% Administr.:"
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
            Left            =   3360
            TabIndex        =   99
            Top             =   7335
            Width           =   1215
         End
         Begin VB.Label LblPcr 
            Alignment       =   1  'Right Justify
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
            Height          =   315
            Left            =   405
            TabIndex        =   98
            Top             =   3780
            Width           =   1605
         End
         Begin VB.Label LblFim 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BackStyle       =   0  'Transparent
            Caption         =   "Fim:"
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
            Height          =   240
            Left            =   7605
            TabIndex        =   97
            Top             =   8085
            Width           =   450
         End
         Begin VB.Label LblInicio 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BackStyle       =   0  'Transparent
            Caption         =   "Início:"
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
            Height          =   315
            Left            =   5280
            TabIndex        =   96
            Top             =   8085
            Width           =   720
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            Caption         =   "Palavra-chave:"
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
            TabIndex        =   95
            Top             =   8400
            Width           =   1875
         End
      End
      Begin MSAdodcLib.Adodc DatFilial 
         Height          =   330
         Left            =   5400
         Top             =   9960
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
         Caption         =   "DatIdentificador"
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
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaContratos.frx":0DDC
      Height          =   3690
      Left            =   0
      TabIndex        =   34
      Top             =   0
      Width           =   9285
      _ExtentX        =   16378
      _ExtentY        =   6509
      _LayoutType     =   4
      _RowHeight      =   27
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Identificação"
      Columns(0).DataField=   "cofa_tx_identificacao"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Centro Custo"
      Columns(1).DataField=   "cere_tx_Descricao"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Contrato"
      Columns(2).DataField=   "cofa_tx_Contrato"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Proposta"
      Columns(3).DataField=   "cofa_tx_Proposta"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Cliente"
      Columns(4).DataField=   "focl_tx_RazaoSocial"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Descrição"
      Columns(5).DataField=   "cofa_tx_descricao"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Valor"
      Columns(6).DataField=   "cofa_vl_valor"
      Columns(6).NumberFormat=   "Standard"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Aditivos"
      Columns(7).DataField=   "cofa_vl_aditivos"
      Columns(7).NumberFormat=   "Standard"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Valor + Aditivos"
      Columns(8).DataField=   "cofa_vl_global"
      Columns(8).NumberFormat=   "Standard"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "ISS(%)"
      Columns(9).DataField=   "cofa_vl_ISS"
      Columns(9).NumberFormat=   "Standard"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "INSS(%)"
      Columns(10).DataField=   "cofa_vl_INSS"
      Columns(10).NumberFormat=   "Standard"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Retenção INSS"
      Columns(11).DataField=   "RetencaoINSS"
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "PIS(%)"
      Columns(12).DataField=   "cofa_vl_PIS"
      Columns(12).NumberFormat=   "Standard"
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Retenção PIS"
      Columns(13).DataField=   "RetencaoPIS"
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "COFINS(%)"
      Columns(14).DataField=   "cofa_vl_COFINS"
      Columns(14).NumberFormat=   "Standard"
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "Retenção COFINS"
      Columns(15).DataField=   "RetencaoCOFINS"
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).Caption=   "CSLL(%)"
      Columns(16).DataField=   "cofa_vl_CSLL"
      Columns(16).NumberFormat=   "Standard"
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(17)._VlistStyle=   0
      Columns(17)._MaxComboItems=   5
      Columns(17).Caption=   "Retenção CSLL"
      Columns(17).DataField=   "RetencaoCSLL"
      Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(18)._VlistStyle=   0
      Columns(18)._MaxComboItems=   5
      Columns(18).Caption=   "IRPJ(%)"
      Columns(18).DataField=   "cofa_vl_IRPJ"
      Columns(18).NumberFormat=   "Standard"
      Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(19)._VlistStyle=   0
      Columns(19)._MaxComboItems=   5
      Columns(19).Caption=   "Retenção IRPJ"
      Columns(19).DataField=   "RetencaoIRPJ"
      Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(20)._VlistStyle=   0
      Columns(20)._MaxComboItems=   5
      Columns(20).Caption=   "Início"
      Columns(20).DataField=   "cofa_dt_inicio"
      Columns(20).NumberFormat=   "dd/MM/yy"
      Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(21)._VlistStyle=   0
      Columns(21)._MaxComboItems=   5
      Columns(21).Caption=   "Fim"
      Columns(21).DataField=   "cofa_dt_fim"
      Columns(21).NumberFormat=   "dd/MM/yy"
      Columns(21)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(22)._VlistStyle=   0
      Columns(22)._MaxComboItems=   5
      Columns(22).Caption=   "Fim/Fim Aditivos"
      Columns(22).DataField=   "cofa_dt_fimaditivos"
      Columns(22).NumberFormat=   "dd/MM/yy"
      Columns(22)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(23)._VlistStyle=   0
      Columns(23)._MaxComboItems=   5
      Columns(23).Caption=   "Item L.C"
      Columns(23).DataField=   "leco_tx_item"
      Columns(23)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(24)._VlistStyle=   0
      Columns(24)._MaxComboItems=   5
      Columns(24).Caption=   "Retenção"
      Columns(24).DataField=   "Retencao"
      Columns(24)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(25)._VlistStyle=   0
      Columns(25)._MaxComboItems=   5
      Columns(25).Caption=   "Identificação"
      Columns(25).DataField=   "iden_tx_Descricao"
      Columns(25)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(26)._VlistStyle=   0
      Columns(26)._MaxComboItems=   5
      Columns(26).Caption=   "% Lucro"
      Columns(26).DataField=   "cofa_vl_percentualLucro"
      Columns(26).NumberFormat=   "Standard"
      Columns(26)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(27)._VlistStyle=   0
      Columns(27)._MaxComboItems=   5
      Columns(27).Caption=   "% Férias Pagas"
      Columns(27).DataField=   "cofa_vl_percentualFeriasPagas"
      Columns(27)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(28)._VlistStyle=   0
      Columns(28)._MaxComboItems=   5
      Columns(28).Caption=   "Data Base Reajuste"
      Columns(28).DataField=   "cofa_dt_baseReajuste"
      Columns(28)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(29)._VlistStyle=   0
      Columns(29)._MaxComboItems=   5
      Columns(29).Caption=   "Gerente"
      Columns(29).DataField=   "func_tx_Nome"
      Columns(29)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(30)._VlistStyle=   0
      Columns(30)._MaxComboItems=   5
      Columns(30).Caption=   "Diretor Responsável"
      Columns(30).DataField=   "nomeDiretor"
      Columns(30)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(31)._VlistStyle=   0
      Columns(31)._MaxComboItems=   5
      Columns(31).Caption=   "Cláusula Renovação"
      Columns(31).DataField=   "clausulaRenovacao"
      Columns(31)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(32)._VlistStyle=   0
      Columns(32)._MaxComboItems=   5
      Columns(32).Caption=   "Área de Atuação"
      Columns(32).DataField=   "cofa_tx_areaAtuacao"
      Columns(32)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(33)._VlistStyle=   0
      Columns(33)._MaxComboItems=   5
      Columns(33).Caption=   "Tipo Contrato"
      Columns(33).DataField=   "cofa_tx_tipoContrato"
      Columns(33)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(34)._VlistStyle=   0
      Columns(34)._MaxComboItems=   5
      Columns(34).Caption=   "Fiscal"
      Columns(34).DataField=   "cofa_tx_nomeFiscal"
      Columns(34)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(35)._VlistStyle=   0
      Columns(35)._MaxComboItems=   5
      Columns(35).Caption=   "Telefone"
      Columns(35).DataField=   "cofa_tx_telefoneFiscal"
      Columns(35)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(36)._VlistStyle=   0
      Columns(36)._MaxComboItems=   5
      Columns(36).Caption=   "E-mail"
      Columns(36).DataField=   "cofa_tx_EmailFiscal"
      Columns(36)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(37)._VlistStyle=   0
      Columns(37)._MaxComboItems=   5
      Columns(37).Caption=   "Preposto"
      Columns(37).DataField=   "cofa_tx_nomePreposto"
      Columns(37)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(38)._VlistStyle=   0
      Columns(38)._MaxComboItems=   5
      Columns(38).Caption=   "Telefone"
      Columns(38).DataField=   "cofa_tx_telefonePreposto"
      Columns(38)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(39)._VlistStyle=   0
      Columns(39)._MaxComboItems=   5
      Columns(39).Caption=   "E-mail"
      Columns(39).DataField=   "cofa_tx_emailPreposto"
      Columns(39)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(40)._VlistStyle=   0
      Columns(40)._MaxComboItems=   5
      Columns(40).Caption=   "Dia do Fechamento"
      Columns(40).DataField=   "cofa_vl_diaFechamento"
      Columns(40)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(41)._VlistStyle=   0
      Columns(41)._MaxComboItems=   5
      Columns(41).Caption=   "% Adm"
      Columns(41).DataField=   "cofa_vl_taxaAdm"
      Columns(41).NumberFormat=   "General Number"
      Columns(41)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(42)._VlistStyle=   0
      Columns(42)._MaxComboItems=   5
      Columns(42).Caption=   "Palavra-chave"
      Columns(42).DataField=   "cofa_tx_palavraChave"
      Columns(42)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   43
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).Locked=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=43"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=20"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=5292"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=5212"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=20"
      Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(15)=   "Column(2).Width=2699"
      Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=2619"
      Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=528"
      Splits(0)._ColumnProps(20)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(22)=   "Column(3).Width=2725"
      Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=2646"
      Splits(0)._ColumnProps(25)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(26)=   "Column(3)._ColStyle=528"
      Splits(0)._ColumnProps(27)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(28)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(29)=   "Column(4).Width=7117"
      Splits(0)._ColumnProps(30)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(4)._WidthInPix=7038"
      Splits(0)._ColumnProps(32)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(33)=   "Column(4)._ColStyle=528"
      Splits(0)._ColumnProps(34)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(35)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(36)=   "Column(5).Width=7938"
      Splits(0)._ColumnProps(37)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(5)._WidthInPix=7858"
      Splits(0)._ColumnProps(39)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(40)=   "Column(5)._ColStyle=528"
      Splits(0)._ColumnProps(41)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(42)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(43)=   "Column(5)._MinWidth=49"
      Splits(0)._ColumnProps(44)=   "Column(6).Width=2884"
      Splits(0)._ColumnProps(45)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(6)._WidthInPix=2805"
      Splits(0)._ColumnProps(47)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(6)._ColStyle=530"
      Splits(0)._ColumnProps(49)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(50)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(51)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(52)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(53)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(54)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(55)=   "Column(7)._ColStyle=18"
      Splits(0)._ColumnProps(56)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(57)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(58)=   "Column(8).Width=2725"
      Splits(0)._ColumnProps(59)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(60)=   "Column(8)._WidthInPix=2646"
      Splits(0)._ColumnProps(61)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(62)=   "Column(8)._ColStyle=18"
      Splits(0)._ColumnProps(63)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(64)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(65)=   "Column(9).Width=1349"
      Splits(0)._ColumnProps(66)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(67)=   "Column(9)._WidthInPix=1270"
      Splits(0)._ColumnProps(68)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(69)=   "Column(9)._ColStyle=530"
      Splits(0)._ColumnProps(70)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(71)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(72)=   "Column(10).Width=1429"
      Splits(0)._ColumnProps(73)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(74)=   "Column(10)._WidthInPix=1349"
      Splits(0)._ColumnProps(75)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(76)=   "Column(10)._ColStyle=530"
      Splits(0)._ColumnProps(77)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(78)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(79)=   "Column(11).Width=1667"
      Splits(0)._ColumnProps(80)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(81)=   "Column(11)._WidthInPix=1588"
      Splits(0)._ColumnProps(82)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(83)=   "Column(11)._ColStyle=529"
      Splits(0)._ColumnProps(84)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(85)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(86)=   "Column(12).Width=1429"
      Splits(0)._ColumnProps(87)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(88)=   "Column(12)._WidthInPix=1349"
      Splits(0)._ColumnProps(89)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(90)=   "Column(12)._ColStyle=530"
      Splits(0)._ColumnProps(91)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(92)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(93)=   "Column(13).Width=1693"
      Splits(0)._ColumnProps(94)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(95)=   "Column(13)._WidthInPix=1614"
      Splits(0)._ColumnProps(96)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(97)=   "Column(13)._ColStyle=529"
      Splits(0)._ColumnProps(98)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(99)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(100)=   "Column(14).Width=1799"
      Splits(0)._ColumnProps(101)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(102)=   "Column(14)._WidthInPix=1720"
      Splits(0)._ColumnProps(103)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(104)=   "Column(14)._ColStyle=530"
      Splits(0)._ColumnProps(105)=   "Column(14).WrapText=1"
      Splits(0)._ColumnProps(106)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(107)=   "Column(15).Width=1746"
      Splits(0)._ColumnProps(108)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(109)=   "Column(15)._WidthInPix=1667"
      Splits(0)._ColumnProps(110)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(111)=   "Column(15)._ColStyle=529"
      Splits(0)._ColumnProps(112)=   "Column(15).WrapText=1"
      Splits(0)._ColumnProps(113)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(114)=   "Column(16).Width=1402"
      Splits(0)._ColumnProps(115)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(116)=   "Column(16)._WidthInPix=1323"
      Splits(0)._ColumnProps(117)=   "Column(16)._EditAlways=0"
      Splits(0)._ColumnProps(118)=   "Column(16)._ColStyle=530"
      Splits(0)._ColumnProps(119)=   "Column(16).WrapText=1"
      Splits(0)._ColumnProps(120)=   "Column(16).Order=17"
      Splits(0)._ColumnProps(121)=   "Column(17).Width=1746"
      Splits(0)._ColumnProps(122)=   "Column(17).DividerColor=0"
      Splits(0)._ColumnProps(123)=   "Column(17)._WidthInPix=1667"
      Splits(0)._ColumnProps(124)=   "Column(17)._EditAlways=0"
      Splits(0)._ColumnProps(125)=   "Column(17)._ColStyle=529"
      Splits(0)._ColumnProps(126)=   "Column(17).WrapText=1"
      Splits(0)._ColumnProps(127)=   "Column(17).Order=18"
      Splits(0)._ColumnProps(128)=   "Column(18).Width=1323"
      Splits(0)._ColumnProps(129)=   "Column(18).DividerColor=0"
      Splits(0)._ColumnProps(130)=   "Column(18)._WidthInPix=1244"
      Splits(0)._ColumnProps(131)=   "Column(18)._EditAlways=0"
      Splits(0)._ColumnProps(132)=   "Column(18)._ColStyle=530"
      Splits(0)._ColumnProps(133)=   "Column(18).WrapText=1"
      Splits(0)._ColumnProps(134)=   "Column(18).Order=19"
      Splits(0)._ColumnProps(135)=   "Column(19).Width=1720"
      Splits(0)._ColumnProps(136)=   "Column(19).DividerColor=0"
      Splits(0)._ColumnProps(137)=   "Column(19)._WidthInPix=1640"
      Splits(0)._ColumnProps(138)=   "Column(19)._EditAlways=0"
      Splits(0)._ColumnProps(139)=   "Column(19)._ColStyle=529"
      Splits(0)._ColumnProps(140)=   "Column(19).WrapText=1"
      Splits(0)._ColumnProps(141)=   "Column(19).Order=20"
      Splits(0)._ColumnProps(142)=   "Column(20).Width=2275"
      Splits(0)._ColumnProps(143)=   "Column(20).DividerColor=0"
      Splits(0)._ColumnProps(144)=   "Column(20)._WidthInPix=2196"
      Splits(0)._ColumnProps(145)=   "Column(20)._EditAlways=0"
      Splits(0)._ColumnProps(146)=   "Column(20)._ColStyle=529"
      Splits(0)._ColumnProps(147)=   "Column(20).WrapText=1"
      Splits(0)._ColumnProps(148)=   "Column(20).Order=21"
      Splits(0)._ColumnProps(149)=   "Column(21).Width=2275"
      Splits(0)._ColumnProps(150)=   "Column(21).DividerColor=0"
      Splits(0)._ColumnProps(151)=   "Column(21)._WidthInPix=2196"
      Splits(0)._ColumnProps(152)=   "Column(21)._EditAlways=0"
      Splits(0)._ColumnProps(153)=   "Column(21)._ColStyle=529"
      Splits(0)._ColumnProps(154)=   "Column(21).WrapText=1"
      Splits(0)._ColumnProps(155)=   "Column(21).Order=22"
      Splits(0)._ColumnProps(156)=   "Column(22).Width=2725"
      Splits(0)._ColumnProps(157)=   "Column(22).DividerColor=0"
      Splits(0)._ColumnProps(158)=   "Column(22)._WidthInPix=2646"
      Splits(0)._ColumnProps(159)=   "Column(22)._EditAlways=0"
      Splits(0)._ColumnProps(160)=   "Column(22)._ColStyle=17"
      Splits(0)._ColumnProps(161)=   "Column(22).WrapText=1"
      Splits(0)._ColumnProps(162)=   "Column(22).Order=23"
      Splits(0)._ColumnProps(163)=   "Column(23).Width=2725"
      Splits(0)._ColumnProps(164)=   "Column(23).DividerColor=0"
      Splits(0)._ColumnProps(165)=   "Column(23)._WidthInPix=2646"
      Splits(0)._ColumnProps(166)=   "Column(23)._EditAlways=0"
      Splits(0)._ColumnProps(167)=   "Column(23)._ColStyle=529"
      Splits(0)._ColumnProps(168)=   "Column(23).WrapText=1"
      Splits(0)._ColumnProps(169)=   "Column(23).Order=24"
      Splits(0)._ColumnProps(170)=   "Column(24).Width=2725"
      Splits(0)._ColumnProps(171)=   "Column(24).DividerColor=0"
      Splits(0)._ColumnProps(172)=   "Column(24)._WidthInPix=2646"
      Splits(0)._ColumnProps(173)=   "Column(24)._EditAlways=0"
      Splits(0)._ColumnProps(174)=   "Column(24)._ColStyle=529"
      Splits(0)._ColumnProps(175)=   "Column(24).WrapText=1"
      Splits(0)._ColumnProps(176)=   "Column(24).Order=25"
      Splits(0)._ColumnProps(177)=   "Column(25).Width=2725"
      Splits(0)._ColumnProps(178)=   "Column(25).DividerColor=0"
      Splits(0)._ColumnProps(179)=   "Column(25)._WidthInPix=2646"
      Splits(0)._ColumnProps(180)=   "Column(25)._EditAlways=0"
      Splits(0)._ColumnProps(181)=   "Column(25)._ColStyle=528"
      Splits(0)._ColumnProps(182)=   "Column(25).WrapText=1"
      Splits(0)._ColumnProps(183)=   "Column(25).Order=26"
      Splits(0)._ColumnProps(184)=   "Column(26).Width=2725"
      Splits(0)._ColumnProps(185)=   "Column(26).DividerColor=0"
      Splits(0)._ColumnProps(186)=   "Column(26)._WidthInPix=2646"
      Splits(0)._ColumnProps(187)=   "Column(26)._EditAlways=0"
      Splits(0)._ColumnProps(188)=   "Column(26)._ColStyle=20"
      Splits(0)._ColumnProps(189)=   "Column(26).WrapText=1"
      Splits(0)._ColumnProps(190)=   "Column(26).Order=27"
      Splits(0)._ColumnProps(191)=   "Column(26)._MinWidth=116354864"
      Splits(0)._ColumnProps(192)=   "Column(27).Width=2725"
      Splits(0)._ColumnProps(193)=   "Column(27).DividerColor=0"
      Splits(0)._ColumnProps(194)=   "Column(27)._WidthInPix=2646"
      Splits(0)._ColumnProps(195)=   "Column(27)._EditAlways=0"
      Splits(0)._ColumnProps(196)=   "Column(27)._ColStyle=18"
      Splits(0)._ColumnProps(197)=   "Column(27).WrapText=1"
      Splits(0)._ColumnProps(198)=   "Column(27).Order=28"
      Splits(0)._ColumnProps(199)=   "Column(27)._MinWidth=-1"
      Splits(0)._ColumnProps(200)=   "Column(28).Width=3519"
      Splits(0)._ColumnProps(201)=   "Column(28).DividerColor=0"
      Splits(0)._ColumnProps(202)=   "Column(28)._WidthInPix=3440"
      Splits(0)._ColumnProps(203)=   "Column(28)._EditAlways=0"
      Splits(0)._ColumnProps(204)=   "Column(28)._ColStyle=17"
      Splits(0)._ColumnProps(205)=   "Column(28).WrapText=1"
      Splits(0)._ColumnProps(206)=   "Column(28).Order=29"
      Splits(0)._ColumnProps(207)=   "Column(29).Width=7117"
      Splits(0)._ColumnProps(208)=   "Column(29).DividerColor=0"
      Splits(0)._ColumnProps(209)=   "Column(29)._WidthInPix=7038"
      Splits(0)._ColumnProps(210)=   "Column(29)._EditAlways=0"
      Splits(0)._ColumnProps(211)=   "Column(29)._ColStyle=20"
      Splits(0)._ColumnProps(212)=   "Column(29).WrapText=1"
      Splits(0)._ColumnProps(213)=   "Column(29).Order=30"
      Splits(0)._ColumnProps(214)=   "Column(29)._MinWidth=-1"
      Splits(0)._ColumnProps(215)=   "Column(30).Width=7117"
      Splits(0)._ColumnProps(216)=   "Column(30).DividerColor=0"
      Splits(0)._ColumnProps(217)=   "Column(30)._WidthInPix=7038"
      Splits(0)._ColumnProps(218)=   "Column(30)._EditAlways=0"
      Splits(0)._ColumnProps(219)=   "Column(30)._ColStyle=20"
      Splits(0)._ColumnProps(220)=   "Column(30).WrapText=1"
      Splits(0)._ColumnProps(221)=   "Column(30).Order=31"
      Splits(0)._ColumnProps(222)=   "Column(31).Width=3519"
      Splits(0)._ColumnProps(223)=   "Column(31).DividerColor=0"
      Splits(0)._ColumnProps(224)=   "Column(31)._WidthInPix=3440"
      Splits(0)._ColumnProps(225)=   "Column(31)._EditAlways=0"
      Splits(0)._ColumnProps(226)=   "Column(31)._ColStyle=17"
      Splits(0)._ColumnProps(227)=   "Column(31).WrapText=1"
      Splits(0)._ColumnProps(228)=   "Column(31).Order=32"
      Splits(0)._ColumnProps(229)=   "Column(32).Width=2725"
      Splits(0)._ColumnProps(230)=   "Column(32).DividerColor=0"
      Splits(0)._ColumnProps(231)=   "Column(32)._WidthInPix=2646"
      Splits(0)._ColumnProps(232)=   "Column(32)._EditAlways=0"
      Splits(0)._ColumnProps(233)=   "Column(32)._ColStyle=20"
      Splits(0)._ColumnProps(234)=   "Column(32).WrapText=1"
      Splits(0)._ColumnProps(235)=   "Column(32).Order=33"
      Splits(0)._ColumnProps(236)=   "Column(33).Width=2725"
      Splits(0)._ColumnProps(237)=   "Column(33).DividerColor=0"
      Splits(0)._ColumnProps(238)=   "Column(33)._WidthInPix=2646"
      Splits(0)._ColumnProps(239)=   "Column(33)._EditAlways=0"
      Splits(0)._ColumnProps(240)=   "Column(33)._ColStyle=20"
      Splits(0)._ColumnProps(241)=   "Column(33).WrapText=1"
      Splits(0)._ColumnProps(242)=   "Column(33).Order=34"
      Splits(0)._ColumnProps(243)=   "Column(34).Width=7117"
      Splits(0)._ColumnProps(244)=   "Column(34).DividerColor=0"
      Splits(0)._ColumnProps(245)=   "Column(34)._WidthInPix=7038"
      Splits(0)._ColumnProps(246)=   "Column(34)._EditAlways=0"
      Splits(0)._ColumnProps(247)=   "Column(34)._ColStyle=20"
      Splits(0)._ColumnProps(248)=   "Column(34).WrapText=1"
      Splits(0)._ColumnProps(249)=   "Column(34).Order=35"
      Splits(0)._ColumnProps(250)=   "Column(35).Width=2725"
      Splits(0)._ColumnProps(251)=   "Column(35).DividerColor=0"
      Splits(0)._ColumnProps(252)=   "Column(35)._WidthInPix=2646"
      Splits(0)._ColumnProps(253)=   "Column(35)._EditAlways=0"
      Splits(0)._ColumnProps(254)=   "Column(35)._ColStyle=20"
      Splits(0)._ColumnProps(255)=   "Column(35).WrapText=1"
      Splits(0)._ColumnProps(256)=   "Column(35).Order=36"
      Splits(0)._ColumnProps(257)=   "Column(36).Width=7117"
      Splits(0)._ColumnProps(258)=   "Column(36).DividerColor=0"
      Splits(0)._ColumnProps(259)=   "Column(36)._WidthInPix=7038"
      Splits(0)._ColumnProps(260)=   "Column(36)._EditAlways=0"
      Splits(0)._ColumnProps(261)=   "Column(36)._ColStyle=20"
      Splits(0)._ColumnProps(262)=   "Column(36).WrapText=1"
      Splits(0)._ColumnProps(263)=   "Column(36).Order=37"
      Splits(0)._ColumnProps(264)=   "Column(37).Width=7117"
      Splits(0)._ColumnProps(265)=   "Column(37).DividerColor=0"
      Splits(0)._ColumnProps(266)=   "Column(37)._WidthInPix=7038"
      Splits(0)._ColumnProps(267)=   "Column(37)._EditAlways=0"
      Splits(0)._ColumnProps(268)=   "Column(37)._ColStyle=20"
      Splits(0)._ColumnProps(269)=   "Column(37).WrapText=1"
      Splits(0)._ColumnProps(270)=   "Column(37).Order=38"
      Splits(0)._ColumnProps(271)=   "Column(38).Width=2725"
      Splits(0)._ColumnProps(272)=   "Column(38).DividerColor=0"
      Splits(0)._ColumnProps(273)=   "Column(38)._WidthInPix=2646"
      Splits(0)._ColumnProps(274)=   "Column(38)._EditAlways=0"
      Splits(0)._ColumnProps(275)=   "Column(38)._ColStyle=20"
      Splits(0)._ColumnProps(276)=   "Column(38).WrapText=1"
      Splits(0)._ColumnProps(277)=   "Column(38).Order=39"
      Splits(0)._ColumnProps(278)=   "Column(39).Width=7117"
      Splits(0)._ColumnProps(279)=   "Column(39).DividerColor=0"
      Splits(0)._ColumnProps(280)=   "Column(39)._WidthInPix=7038"
      Splits(0)._ColumnProps(281)=   "Column(39)._EditAlways=0"
      Splits(0)._ColumnProps(282)=   "Column(39)._ColStyle=20"
      Splits(0)._ColumnProps(283)=   "Column(39).WrapText=1"
      Splits(0)._ColumnProps(284)=   "Column(39).Order=40"
      Splits(0)._ColumnProps(285)=   "Column(40).Width=1773"
      Splits(0)._ColumnProps(286)=   "Column(40).DividerColor=0"
      Splits(0)._ColumnProps(287)=   "Column(40)._WidthInPix=1693"
      Splits(0)._ColumnProps(288)=   "Column(40)._EditAlways=0"
      Splits(0)._ColumnProps(289)=   "Column(40)._ColStyle=17"
      Splits(0)._ColumnProps(290)=   "Column(40).WrapText=1"
      Splits(0)._ColumnProps(291)=   "Column(40).Order=41"
      Splits(0)._ColumnProps(292)=   "Column(41).Width=2725"
      Splits(0)._ColumnProps(293)=   "Column(41).DividerColor=0"
      Splits(0)._ColumnProps(294)=   "Column(41)._WidthInPix=2646"
      Splits(0)._ColumnProps(295)=   "Column(41)._EditAlways=0"
      Splits(0)._ColumnProps(296)=   "Column(41)._ColStyle=18"
      Splits(0)._ColumnProps(297)=   "Column(41).WrapText=1"
      Splits(0)._ColumnProps(298)=   "Column(41).Order=42"
      Splits(0)._ColumnProps(299)=   "Column(42).Width=2725"
      Splits(0)._ColumnProps(300)=   "Column(42).DividerColor=0"
      Splits(0)._ColumnProps(301)=   "Column(42)._WidthInPix=2646"
      Splits(0)._ColumnProps(302)=   "Column(42)._EditAlways=0"
      Splits(0)._ColumnProps(303)=   "Column(42)._ColStyle=20"
      Splits(0)._ColumnProps(304)=   "Column(42).WrapText=1"
      Splits(0)._ColumnProps(305)=   "Column(42).Order=43"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DefColWidth     =   0
      HeadLines       =   2
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   12632256
      RowDividerColor =   12632256
      RowSubDividerColor=   12632256
      DirectionAfterEnter=   1
      MaxRows         =   250000
      ViewColumnCaptionWidth=   0
      ViewColumnWidth =   0
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
      _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1,.alignment=2"
      _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=154,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=151,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=152,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=153,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=162,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=159,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=160,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=161,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=54,.parent=13,.alignment=0"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=51,.parent=14,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=52,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=53,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=50,.parent=13,.alignment=0"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14,.alignment=2"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=46,.parent=13,.alignment=0"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=43,.parent=14,.alignment=2"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=44,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=45,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=28,.parent=13,.alignment=0"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=26,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=27,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=32,.parent=13,.alignment=1"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=29,.parent=14,.alignment=2"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=30,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=31,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=90,.parent=13,.alignment=1"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=87,.parent=14"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=88,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=89,.parent=17"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=94,.parent=13,.alignment=1"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=91,.parent=14"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=92,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=93,.parent=17"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=66,.parent=13,.alignment=1"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=63,.parent=14,.alignment=2"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=64,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=65,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=170,.parent=13,.alignment=1"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=167,.parent=14,.alignment=2"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=168,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=169,.parent=17"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=190,.parent=13,.alignment=2"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=187,.parent=14,.alignment=2"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=188,.parent=15"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=189,.parent=17"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=174,.parent=13,.alignment=1"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=171,.parent=14,.alignment=2"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=172,.parent=15"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=173,.parent=17"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=194,.parent=13,.alignment=2"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=191,.parent=14,.alignment=2"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=192,.parent=15"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=193,.parent=17"
      _StyleDefs(92)  =   "Splits(0).Columns(14).Style:id=178,.parent=13,.alignment=1"
      _StyleDefs(93)  =   "Splits(0).Columns(14).HeadingStyle:id=175,.parent=14,.alignment=2"
      _StyleDefs(94)  =   "Splits(0).Columns(14).FooterStyle:id=176,.parent=15"
      _StyleDefs(95)  =   "Splits(0).Columns(14).EditorStyle:id=177,.parent=17"
      _StyleDefs(96)  =   "Splits(0).Columns(15).Style:id=198,.parent=13,.alignment=2"
      _StyleDefs(97)  =   "Splits(0).Columns(15).HeadingStyle:id=195,.parent=14,.alignment=2"
      _StyleDefs(98)  =   "Splits(0).Columns(15).FooterStyle:id=196,.parent=15"
      _StyleDefs(99)  =   "Splits(0).Columns(15).EditorStyle:id=197,.parent=17"
      _StyleDefs(100) =   "Splits(0).Columns(16).Style:id=182,.parent=13,.alignment=1"
      _StyleDefs(101) =   "Splits(0).Columns(16).HeadingStyle:id=179,.parent=14,.alignment=2"
      _StyleDefs(102) =   "Splits(0).Columns(16).FooterStyle:id=180,.parent=15"
      _StyleDefs(103) =   "Splits(0).Columns(16).EditorStyle:id=181,.parent=17"
      _StyleDefs(104) =   "Splits(0).Columns(17).Style:id=202,.parent=13,.alignment=2"
      _StyleDefs(105) =   "Splits(0).Columns(17).HeadingStyle:id=199,.parent=14,.alignment=2"
      _StyleDefs(106) =   "Splits(0).Columns(17).FooterStyle:id=200,.parent=15"
      _StyleDefs(107) =   "Splits(0).Columns(17).EditorStyle:id=201,.parent=17"
      _StyleDefs(108) =   "Splits(0).Columns(18).Style:id=186,.parent=13,.alignment=1"
      _StyleDefs(109) =   "Splits(0).Columns(18).HeadingStyle:id=183,.parent=14,.alignment=2"
      _StyleDefs(110) =   "Splits(0).Columns(18).FooterStyle:id=184,.parent=15"
      _StyleDefs(111) =   "Splits(0).Columns(18).EditorStyle:id=185,.parent=17"
      _StyleDefs(112) =   "Splits(0).Columns(19).Style:id=206,.parent=13,.alignment=2"
      _StyleDefs(113) =   "Splits(0).Columns(19).HeadingStyle:id=203,.parent=14,.alignment=2"
      _StyleDefs(114) =   "Splits(0).Columns(19).FooterStyle:id=204,.parent=15"
      _StyleDefs(115) =   "Splits(0).Columns(19).EditorStyle:id=205,.parent=17"
      _StyleDefs(116) =   "Splits(0).Columns(20).Style:id=58,.parent=13,.alignment=2"
      _StyleDefs(117) =   "Splits(0).Columns(20).HeadingStyle:id=55,.parent=14,.alignment=2"
      _StyleDefs(118) =   "Splits(0).Columns(20).FooterStyle:id=56,.parent=15"
      _StyleDefs(119) =   "Splits(0).Columns(20).EditorStyle:id=57,.parent=17"
      _StyleDefs(120) =   "Splits(0).Columns(21).Style:id=62,.parent=13,.alignment=2"
      _StyleDefs(121) =   "Splits(0).Columns(21).HeadingStyle:id=59,.parent=14,.alignment=2"
      _StyleDefs(122) =   "Splits(0).Columns(21).FooterStyle:id=60,.parent=15"
      _StyleDefs(123) =   "Splits(0).Columns(21).EditorStyle:id=61,.parent=17"
      _StyleDefs(124) =   "Splits(0).Columns(22).Style:id=98,.parent=13,.alignment=2"
      _StyleDefs(125) =   "Splits(0).Columns(22).HeadingStyle:id=95,.parent=14"
      _StyleDefs(126) =   "Splits(0).Columns(22).FooterStyle:id=96,.parent=15"
      _StyleDefs(127) =   "Splits(0).Columns(22).EditorStyle:id=97,.parent=17"
      _StyleDefs(128) =   "Splits(0).Columns(23).Style:id=70,.parent=13,.alignment=2"
      _StyleDefs(129) =   "Splits(0).Columns(23).HeadingStyle:id=67,.parent=14,.alignment=2"
      _StyleDefs(130) =   "Splits(0).Columns(23).FooterStyle:id=68,.parent=15"
      _StyleDefs(131) =   "Splits(0).Columns(23).EditorStyle:id=69,.parent=17"
      _StyleDefs(132) =   "Splits(0).Columns(24).Style:id=158,.parent=13,.alignment=2"
      _StyleDefs(133) =   "Splits(0).Columns(24).HeadingStyle:id=155,.parent=14,.alignment=2"
      _StyleDefs(134) =   "Splits(0).Columns(24).FooterStyle:id=156,.parent=15"
      _StyleDefs(135) =   "Splits(0).Columns(24).EditorStyle:id=157,.parent=17"
      _StyleDefs(136) =   "Splits(0).Columns(25).Style:id=74,.parent=13,.alignment=0"
      _StyleDefs(137) =   "Splits(0).Columns(25).HeadingStyle:id=71,.parent=14,.alignment=2"
      _StyleDefs(138) =   "Splits(0).Columns(25).FooterStyle:id=72,.parent=15"
      _StyleDefs(139) =   "Splits(0).Columns(25).EditorStyle:id=73,.parent=17"
      _StyleDefs(140) =   "Splits(0).Columns(26).Style:id=78,.parent=13"
      _StyleDefs(141) =   "Splits(0).Columns(26).HeadingStyle:id=75,.parent=14"
      _StyleDefs(142) =   "Splits(0).Columns(26).FooterStyle:id=76,.parent=15"
      _StyleDefs(143) =   "Splits(0).Columns(26).EditorStyle:id=77,.parent=17"
      _StyleDefs(144) =   "Splits(0).Columns(27).Style:id=86,.parent=13,.alignment=1"
      _StyleDefs(145) =   "Splits(0).Columns(27).HeadingStyle:id=83,.parent=14"
      _StyleDefs(146) =   "Splits(0).Columns(27).FooterStyle:id=84,.parent=15"
      _StyleDefs(147) =   "Splits(0).Columns(27).EditorStyle:id=85,.parent=17"
      _StyleDefs(148) =   "Splits(0).Columns(28).Style:id=142,.parent=13,.alignment=2"
      _StyleDefs(149) =   "Splits(0).Columns(28).HeadingStyle:id=139,.parent=14"
      _StyleDefs(150) =   "Splits(0).Columns(28).FooterStyle:id=140,.parent=15"
      _StyleDefs(151) =   "Splits(0).Columns(28).EditorStyle:id=141,.parent=17"
      _StyleDefs(152) =   "Splits(0).Columns(29).Style:id=82,.parent=13"
      _StyleDefs(153) =   "Splits(0).Columns(29).HeadingStyle:id=79,.parent=14"
      _StyleDefs(154) =   "Splits(0).Columns(29).FooterStyle:id=80,.parent=15"
      _StyleDefs(155) =   "Splits(0).Columns(29).EditorStyle:id=81,.parent=17"
      _StyleDefs(156) =   "Splits(0).Columns(30).Style:id=102,.parent=13"
      _StyleDefs(157) =   "Splits(0).Columns(30).HeadingStyle:id=99,.parent=14"
      _StyleDefs(158) =   "Splits(0).Columns(30).FooterStyle:id=100,.parent=15"
      _StyleDefs(159) =   "Splits(0).Columns(30).EditorStyle:id=101,.parent=17"
      _StyleDefs(160) =   "Splits(0).Columns(31).Style:id=138,.parent=13,.alignment=2"
      _StyleDefs(161) =   "Splits(0).Columns(31).HeadingStyle:id=135,.parent=14"
      _StyleDefs(162) =   "Splits(0).Columns(31).FooterStyle:id=136,.parent=15"
      _StyleDefs(163) =   "Splits(0).Columns(31).EditorStyle:id=137,.parent=17"
      _StyleDefs(164) =   "Splits(0).Columns(32).Style:id=106,.parent=13"
      _StyleDefs(165) =   "Splits(0).Columns(32).HeadingStyle:id=103,.parent=14"
      _StyleDefs(166) =   "Splits(0).Columns(32).FooterStyle:id=104,.parent=15"
      _StyleDefs(167) =   "Splits(0).Columns(32).EditorStyle:id=105,.parent=17"
      _StyleDefs(168) =   "Splits(0).Columns(33).Style:id=110,.parent=13"
      _StyleDefs(169) =   "Splits(0).Columns(33).HeadingStyle:id=107,.parent=14"
      _StyleDefs(170) =   "Splits(0).Columns(33).FooterStyle:id=108,.parent=15"
      _StyleDefs(171) =   "Splits(0).Columns(33).EditorStyle:id=109,.parent=17"
      _StyleDefs(172) =   "Splits(0).Columns(34).Style:id=114,.parent=13"
      _StyleDefs(173) =   "Splits(0).Columns(34).HeadingStyle:id=111,.parent=14"
      _StyleDefs(174) =   "Splits(0).Columns(34).FooterStyle:id=112,.parent=15"
      _StyleDefs(175) =   "Splits(0).Columns(34).EditorStyle:id=113,.parent=17"
      _StyleDefs(176) =   "Splits(0).Columns(35).Style:id=118,.parent=13"
      _StyleDefs(177) =   "Splits(0).Columns(35).HeadingStyle:id=115,.parent=14"
      _StyleDefs(178) =   "Splits(0).Columns(35).FooterStyle:id=116,.parent=15"
      _StyleDefs(179) =   "Splits(0).Columns(35).EditorStyle:id=117,.parent=17"
      _StyleDefs(180) =   "Splits(0).Columns(36).Style:id=122,.parent=13"
      _StyleDefs(181) =   "Splits(0).Columns(36).HeadingStyle:id=119,.parent=14"
      _StyleDefs(182) =   "Splits(0).Columns(36).FooterStyle:id=120,.parent=15"
      _StyleDefs(183) =   "Splits(0).Columns(36).EditorStyle:id=121,.parent=17"
      _StyleDefs(184) =   "Splits(0).Columns(37).Style:id=126,.parent=13"
      _StyleDefs(185) =   "Splits(0).Columns(37).HeadingStyle:id=123,.parent=14"
      _StyleDefs(186) =   "Splits(0).Columns(37).FooterStyle:id=124,.parent=15"
      _StyleDefs(187) =   "Splits(0).Columns(37).EditorStyle:id=125,.parent=17"
      _StyleDefs(188) =   "Splits(0).Columns(38).Style:id=130,.parent=13"
      _StyleDefs(189) =   "Splits(0).Columns(38).HeadingStyle:id=127,.parent=14"
      _StyleDefs(190) =   "Splits(0).Columns(38).FooterStyle:id=128,.parent=15"
      _StyleDefs(191) =   "Splits(0).Columns(38).EditorStyle:id=129,.parent=17"
      _StyleDefs(192) =   "Splits(0).Columns(39).Style:id=134,.parent=13"
      _StyleDefs(193) =   "Splits(0).Columns(39).HeadingStyle:id=131,.parent=14"
      _StyleDefs(194) =   "Splits(0).Columns(39).FooterStyle:id=132,.parent=15"
      _StyleDefs(195) =   "Splits(0).Columns(39).EditorStyle:id=133,.parent=17"
      _StyleDefs(196) =   "Splits(0).Columns(40).Style:id=146,.parent=13,.alignment=2"
      _StyleDefs(197) =   "Splits(0).Columns(40).HeadingStyle:id=143,.parent=14"
      _StyleDefs(198) =   "Splits(0).Columns(40).FooterStyle:id=144,.parent=15"
      _StyleDefs(199) =   "Splits(0).Columns(40).EditorStyle:id=145,.parent=17"
      _StyleDefs(200) =   "Splits(0).Columns(41).Style:id=150,.parent=13,.alignment=1"
      _StyleDefs(201) =   "Splits(0).Columns(41).HeadingStyle:id=147,.parent=14"
      _StyleDefs(202) =   "Splits(0).Columns(41).FooterStyle:id=148,.parent=15"
      _StyleDefs(203) =   "Splits(0).Columns(41).EditorStyle:id=149,.parent=17"
      _StyleDefs(204) =   "Splits(0).Columns(42).Style:id=166,.parent=13"
      _StyleDefs(205) =   "Splits(0).Columns(42).HeadingStyle:id=163,.parent=14"
      _StyleDefs(206) =   "Splits(0).Columns(42).FooterStyle:id=164,.parent=15"
      _StyleDefs(207) =   "Splits(0).Columns(42).EditorStyle:id=165,.parent=17"
      _StyleDefs(208) =   "Named:id=33:Normal"
      _StyleDefs(209) =   ":id=33,.parent=0"
      _StyleDefs(210) =   "Named:id=34:Heading"
      _StyleDefs(211) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(212) =   ":id=34,.wraptext=-1"
      _StyleDefs(213) =   "Named:id=35:Footing"
      _StyleDefs(214) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(215) =   "Named:id=36:Selected"
      _StyleDefs(216) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(217) =   "Named:id=37:Caption"
      _StyleDefs(218) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(219) =   "Named:id=38:HighlightRow"
      _StyleDefs(220) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(221) =   "Named:id=39:EvenRow"
      _StyleDefs(222) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(223) =   "Named:id=40:OddRow"
      _StyleDefs(224) =   ":id=40,.parent=33"
      _StyleDefs(225) =   "Named:id=41:RecordSelector"
      _StyleDefs(226) =   ":id=41,.parent=34"
      _StyleDefs(227) =   "Named:id=42:FilterBar"
      _StyleDefs(228) =   ":id=42,.parent=33"
   End
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaContratos.frx":0DF1
      Height          =   315
      Left            =   2925
      TabIndex        =   31
      Top             =   4125
      Width           =   4920
      _ExtentX        =   8678
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "cofa_tx_contrato"
      BoundColumn     =   "cofa_cd_codigo"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   240
      Top             =   9480
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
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
   Begin Threed.SSPanel PanBotoes 
      Height          =   600
      Left            =   150
      TabIndex        =   30
      Top             =   4500
      Width           =   10545
      _Version        =   65536
      _ExtentX        =   18600
      _ExtentY        =   1058
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   0
      Begin VB.CommandButton cmdRelatorio 
         Caption         =   "Relatório"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   3840
         TabIndex        =   158
         Top             =   0
         Width           =   1020
      End
      Begin VB.CommandButton cmdExport 
         Height          =   330
         Left            =   9960
         Picture         =   "TelaContratos.frx":0E06
         Style           =   1  'Graphical
         TabIndex        =   35
         Top             =   0
         Width           =   375
      End
      Begin VB.CommandButton CmdSair 
         Caption         =   "&Sair"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   8790
         TabIndex        =   29
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdImprimir 
         Caption         =   "Im&primir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7545
         TabIndex        =   28
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdOrdem 
         Caption         =   "&Ordem"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6300
         TabIndex        =   27
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton Botao_Fil 
         Caption         =   "Se&leções"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   5055
         TabIndex        =   26
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdExcluir 
         Caption         =   "&Excluir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2640
         TabIndex        =   25
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdInserir 
         BackColor       =   &H00000000&
         Caption         =   "&Inserir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   150
         TabIndex        =   1
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdAlterar 
         BackColor       =   &H00000000&
         Caption         =   "&Alterar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1365
         TabIndex        =   24
         Top             =   15
         Width           =   1020
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CheckBox chbExibirApenasAtivos 
      Caption         =   "Exibir apenas ativos"
      Height          =   255
      Left            =   6960
      TabIndex        =   36
      Top             =   4440
      Width           =   2295
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      Caption         =   "Localizar Descrição:"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   165
      TabIndex        =   33
      Top             =   4160
      Width           =   2670
   End
End
Attribute VB_Name = "TelaContratos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Dim Tipos() As String * 1
Dim Quantid As Long
Dim ResFormulario As Object
Dim KeyAscii As Integer
Dim errLoop As ADODB.Error
Dim StrError As String

Dim XLF_PERCENTISS As Double    'Armazena o % de iss default cadastrado na tabela de empresas
'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PRIMEIRAVEZ As Boolean

Dim FRM_CONTFIL As Integer ' Contador que armazena o número de filtros ativos
Dim FRM_ORDEM As String ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_CAMPOS_OBRIG As String ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TIPOVAR As String ' Tipo do campo a ser filtrado
Dim FRM_FILTROORIG As String ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FILTROATUAL As String ' Indica o filtro atual da tabela corrente
Dim FRM_FILTRA_ESPECIAL As Integer ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_TEM_FILTRO As Boolean ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_CONTELAORDEM As Integer ' Indica o número de chaves utilizados para ordenação
Dim FRM_QUANTID As Long  ' Quantidade de registros da tabela
Dim FRM_FILTROU As Boolean ' Informa se Algum campo foi filtrado
Dim FRM_ORDENS() As Integer    ' Vetor que mantem a ordem dos campos
Dim FRM_FILTROS() As String ' Array para armazenar os Filtros da Tabela

Dim FRM_BARRAFERRAMENTASPRESSIONADA As Boolean
Dim FRM_VARIASVEZES As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XINSERIR As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XORIGEM As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLATIVO As String        'Atualizar o SQL Ativo após modificações de filtro e ordem

Dim VFO_ADITIVOS As New XArray
Dim VFO_REAJUSTES As New XArray
Dim clausulaRenovacao As Integer


Sub subAjustaTelaContratos()
    Formulario.Top = 0
    Formulario.Height = Resolucaoy - 1380
    Formulario.Width = ResolucaoX - 60
    Formulario.Left = 5
    Formulario.TDBGrid1.Top = 20
    Formulario.TDBGrid1.Left = 75
    Formulario.TDBGrid1.Width = Formulario.Width - 300
    Formulario.TDBGrid1.Height = Formulario.Height - Formulario.TDBGrid1.Top - Formulario.PanBotoes.Height - Formulario.cboLocalizar.Height - 150
    Formulario.lblLocalizar.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + 50
    Formulario.cboLocalizar.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + 50
    Formulario.chbExibirApenasAtivos.Top = Formulario.cboLocalizar.Top + 50
    Formulario.chbExibirApenasAtivos.Left = Formulario.cboLocalizar.Left + Formulario.cboLocalizar.Width + 100
    Formulario.Adodc1.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + 50
    Formulario.PanBotoes.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + Formulario.cboLocalizar.Height + 100
    Formulario.PanBotoes.Left = 75 + (Formulario.TDBGrid1.Width - Formulario.PanBotoes.Width) / 2
End Sub


Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        FRM_CONTFIL = ContFil
        FRM_ORDEM = Ordem
        FRM_CAMPOS_OBRIG = Campos_Obrig
        FRM_TIPOVAR = TipoVar
        FRM_FILTROORIG = FiltroOrig
        FRM_FILTROATUAL = FiltroAtual
        FRM_FILTRA_ESPECIAL = filtra_especial
        FRM_TEM_FILTRO = Tem_Filtro
        FRM_CONTELAORDEM = ConTelaOrdem
        FRM_QUANTID = Quantid
        FRM_FILTROU = Filtrou
        FRM_BARRAFERRAMENTASPRESSIONADA = BarraFerramentasPressionada
        FRM_VARIASVEZES = VariasVezes
        FRM_XINSERIR = XInserir
        FRM_XORIGEM = XOrigem
        FRM_SQLATIVO = SQLAtivo
        
        ReDim FRM_FILTROS(UBound(Filtros, 1), UBound(Filtros, 2))
        ReDim FRM_ORDENS(UBound(Ordens, 1)) As Integer
        
        For Count = LBound(Filtros, 1) To UBound(Filtros, 1)
            For Count2 = LBound(Filtros, 2) To UBound(Filtros, 2)
                FRM_FILTROS(Count, Count2) = Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(Ordens) To UBound(Ordens)
            FRM_ORDENS(Count) = Ordens(Count)
        Next Count
    ElseIf GuardaOUPegaValores = "P" Then  'Regravando os valores relativos a tela atual variáveis de definição da tela
        ContFil = FRM_CONTFIL
        Ordem = FRM_ORDEM
        Campos_Obrig = FRM_CAMPOS_OBRIG
        TipoVar = FRM_TIPOVAR
        FiltroOrig = FRM_FILTROORIG
        FiltroAtual = FRM_FILTROATUAL
        filtra_especial = FRM_FILTRA_ESPECIAL
        Tem_Filtro = FRM_TEM_FILTRO
        ConTelaOrdem = FRM_CONTELAORDEM
        Quantid = FRM_QUANTID
        Filtrou = FRM_FILTROU
        BarraFerramentasPressionada = FRM_BARRAFERRAMENTASPRESSIONADA
        VariasVezes = FRM_VARIASVEZES
        XInserir = FRM_XINSERIR
        XOrigem = FRM_XORIGEM
        SQLAtivo = FRM_SQLATIVO

        ReDim Filtros(UBound(FRM_FILTROS, 1), UBound(FRM_FILTROS, 2))
        ReDim Ordens(UBound(FRM_ORDENS, 1))
        
        For Count = LBound(FRM_FILTROS, 1) To UBound(FRM_FILTROS, 1)
            For Count2 = LBound(FRM_FILTROS, 2) To UBound(FRM_FILTROS, 2)
                Filtros(Count, Count2) = FRM_FILTROS(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(FRM_ORDENS) To UBound(FRM_ORDENS)
            Ordens(Count) = FRM_ORDENS(Count)
        Next Count
    End If
End Sub


Private Sub GravaVetor(Tabela As String, CamposTabela As String, Tipos As Variant, QtdCampos As Byte, Colunas As Variant, Complemento As String, Vetor As XArray, Grid As TDBGrid)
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
    If Vetor(0, 1) <> Empty Then
        If Complemento <> "" Then
            Complemento = ", " & Complemento
        End If
        
        For x = 0 To Vetor.UpperBound(1)
            Valores = ""
            For y = 0 To QtdCampos - 1
                If Valores <> "" Then
                    If Tipos(y) = "N" Then
                        'Valores = Valores & ", " & Str(Vetor(x, Colunas(y)))
                        'Qdo o valor é "" ocorre Type Mismatch com o uso da função Str
                        Valores = Valores & ", " & FunNuloBancoVal(Vetor(x, Colunas(y)))
                    ElseIf Tipos(y) = "T" Then
                        Valores = Valores & ", '" & FunTrataString(Vetor(x, Colunas(y))) & "'"
                    ElseIf Tipos(y) = "D" Then
                        Valores = Valores & "," & FunNuloData(Vetor(x, Colunas(y)), NomeSgbd) & ""
                    End If
                Else
                    If Tipos(y) = "N" Then
                        'Valores = Valores & ", " & Str(Vetor(x, Colunas(y)))
                        'Qdo o valor é "" ocorre Type Mismatch com o uso da função Str
                        Valores = FunNuloBancoVal(Vetor(x, Colunas(y)))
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

Private Sub SubHabilitaBotoes()
    'Objetivo: Habilita os Botões da Tela
    CmdInserir.Enabled = True
    CmdAlterar.Enabled = True
    CmdExcluir.Enabled = True
    CmdSair.Enabled = True
    CmdImprimir.Enabled = True
    CmdOrdem.Enabled = True

    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       Botao_Fil.Enabled = False
    Else
       Botao_Fil.Enabled = True
    End If
End Sub
Private Sub SubDesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    Botao_Fil.Enabled = False
    CmdSair.Enabled = False
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
End Sub

Private Sub Botao_Fil_Click()
    Dim Fil As Integer
    SubDesabilitaBotoes
    
    Set Formulario = TelaContratos
    subTelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    subTelaValoresGlobais "G"

    If Filtrou = True Then
        Fil = ContFil
        subContaReg Adodc1
        'Adodc1.Refresh TestesubrecarregadadosNV
        subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        ContFil = Fil
    End If

    SubHabilitaBotoes
    
    If FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdOrdem.Enabled = False
       CmdImprimir.Enabled = False
    End If
    
    TDBGrid1.SetFocus
End Sub

Private Sub Botao_Fil_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Mostra os filtros ativos da tabela"
End Sub

Private Sub cboLocalizar_Click(Area As Integer)
    If Area = 2 Then
        Adodc1.Recordset.bookmark = cboLocalizar.SelectedItem
    End If

End Sub

Private Sub cboLocalizar_KeyUp(KeyCode As Integer, Shift As Integer)
    If cboLocalizar.BoundText <> "" Then
        Adodc1.Recordset.bookmark = cboLocalizar.SelectedItem
    End If

End Sub

Private Sub cboLocalizar_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If cboLocalizar.BoundText <> "" Then
        Adodc1.Recordset.bookmark = cboLocalizar.SelectedItem
    End If

End Sub

Private Sub chbExibirApenasAtivos_Click()
On Error GoTo TrataErro

    If (chbExibirApenasAtivos.Value = 1) Then
        subCarregaDadosNV Adodc1, "", "cofa_tx_Descricao", "", "SELECT * FROM ConsFatContratosFats WHERE (cofa_dt_fimaditivos IS NULL OR cofa_dt_fimaditivos >= CAST(FLOOR(CAST( getdate() AS float)) AS datetime)) AND empr_cd_empresa = " & PCodEmpresa
    Else
        subCarregaDadosNV Adodc1, "", "cofa_tx_Descricao", "", "SELECT * FROM ConsFatContratosFats WHERE empr_cd_empresa = " & PCodEmpresa
    End If
Exit Sub
TrataErro:
    MsgBox "Entre em contato com o suporte. Detalhe: " & Err.Description, vbCritical, "Erro"

End Sub

Private Sub CmdAlterar_Click()

    TelaContratos.MousePointer = vbHourglass
        
    PanBotoes.Enabled = False
    PanContratos.Enabled = True
    OptSemRetencao.Value = Checked
    OptSemRetencaoINSS.Value = Checked
    OptSemRetencaoPIS.Value = Checked
    OptSemRetencaoCOFINS.Value = Checked
    OptSemRetencaoCSLL.Value = Checked
    OptSemRetencaoIRPJ.Value = Checked
    PanContratos.Tag = Adodc1.Recordset.Fields("cofa_cd_Codigo")
    PanContratos.Top = (TDBGrid1.Height - PanContratos.Height) / 2
    PanContratos.Left = (TDBGrid1.Width - PanContratos.Width) / 2
    PanContratos.Caption = " Alteração de Contrato"
    PanContratos.Visible = True
    txtIdentificacao.Text = FunNulo(Adodc1.Recordset.Fields("cofa_tx_Identificacao"))
    TxtContrato.Text = Adodc1.Recordset.Fields("cofa_tx_Contrato")
    TxtProposta.Text = Adodc1.Recordset.Fields("cofa_tx_Proposta")
    CboFornecedor.BoundText = Adodc1.Recordset.Fields("focl_cd_Forncli")
    CboCNAE.BoundText = FunNulo(Adodc1.Recordset.Fields("cnsc_cd_CnaeSubClasse"))
    TxtPrefeituraEmissao.Text = FunNulo(Adodc1.Recordset.Fields("cofa_tx_PrefeituraEmissao"))
    TxtLocalPrestacaoServico.Text = FunNulo(Adodc1.Recordset.Fields("cofa_tx_LocalPrestacaoServico"))
    TxtISSDevido.Text = FunNulo(Adodc1.Recordset.Fields("cofa_tx_ISSDevido"))
    TxtTextoNF.Text = FunNulo(Adodc1.Recordset.Fields("cofa_tx_TextoParaNF"))
    TxtPrazoEmissaoNF.Text = FunNulo(Adodc1.Recordset.Fields("cofa_tx_PrazoEmissaoNF"))
    If Adodc1.Recordset.Fields("cofa_tx_areaAtuacao") <> "" Then
        CboAreaAtuacao.Text = Adodc1.Recordset.Fields("cofa_tx_areaAtuacao")
    Else
        CboAreaAtuacao.ListIndex = 0
    End If
    If Adodc1.Recordset.Fields("cofa_tx_tipoContrato") <> "" Then
        CboTipoContrato.Text = Adodc1.Recordset.Fields("cofa_tx_tipoContrato")
    Else
        CboTipoContrato.ListIndex = 0
    End If
    If Adodc1.Recordset.Fields("cofa_vl_diaFechamento") <> "" Then
        CboDiaFechamento.ListIndex = Adodc1.Recordset.Fields("cofa_vl_diaFechamento")
    End If
    TxtDescricao.Text = Adodc1.Recordset.Fields("cofa_tx_descricao")
    txtValor.Text = Format(Adodc1.Recordset.Fields("cofa_vl_valor"), "standard")
    TxtISS.Text = Format(FunNulo(Adodc1.Recordset.Fields("cofa_vl_ISS")), "standard")
    TxtINSS.Text = Format(FunNulo(Adodc1.Recordset.Fields("cofa_vl_INSS")), "standard")
    TxtPIS.Text = Format(FunNulo(Adodc1.Recordset.Fields("cofa_vl_PIS")), "standard")
    TxtCOFINS.Text = Format(FunNulo(Adodc1.Recordset.Fields("cofa_vl_COFINS")), "standard")
    TxtCSLL.Text = Format(FunNulo(Adodc1.Recordset.Fields("cofa_vl_CSLL")), "standard")
    TxtIRPJ.Text = Format(FunNulo(Adodc1.Recordset.Fields("cofa_vl_IRPJ")), "standard")
    DtpInicio.Value = FunNulo(Adodc1.Recordset.Fields("cofa_dt_inicio"))
    DtpFim.Value = FunNulo(Adodc1.Recordset.Fields("cofa_dt_fim"))
    txtPercentualLucro.Text = Format(Adodc1.Recordset.Fields("cofa_vl_percentualLucro"), "standard")
    TxtPercentualGarantia.Text = Format(Adodc1.Recordset.Fields("cofa_vl_GarantiaContrato"), "standard")
    If Adodc1.Recordset.Fields("cofa_tx_nomeFiscal") <> "" Then
        txtNomeFiscal.Text = Adodc1.Recordset.Fields("cofa_tx_nomeFiscal")
    End If
    If Adodc1.Recordset.Fields("cofa_tx_telefoneFiscal") <> "" Then
        txtTelefoneFiscal.Mask = ""
        txtTelefoneFiscal.PromptInclude = False
        txtTelefoneFiscal.Text = Adodc1.Recordset.Fields("cofa_tx_telefoneFiscal")
        txtTelefoneFiscal.PromptInclude = True
    End If
    If Adodc1.Recordset.Fields("cofa_tx_emailFiscal") <> "" Then
        txtEmailFiscal.Text = Adodc1.Recordset.Fields("cofa_tx_emailFiscal")
    End If
    If Adodc1.Recordset.Fields("cofa_tx_nomePreposto") <> "" Then
        txtNomePreposto.Text = Adodc1.Recordset.Fields("cofa_tx_nomePreposto")
    End If
    If Adodc1.Recordset.Fields("cofa_tx_telefonePreposto") <> "" Then
        txtTelefonePreposto.PromptInclude = False
        txtTelefonePreposto.Text = Adodc1.Recordset.Fields("cofa_tx_telefonePreposto")
        txtTelefonePreposto.PromptInclude = True
    End If
    If Adodc1.Recordset.Fields("cofa_tx_emailPreposto") <> "" Then
        txtEmailPreposto.Text = Adodc1.Recordset.Fields("cofa_tx_emailPreposto")
    End If
    If Adodc1.Recordset.Fields("cofa_tx_nomeGerente") <> "" Then
        txtNomeGerente.Text = Adodc1.Recordset.Fields("cofa_tx_nomeGerente")
    End If
    If Adodc1.Recordset.Fields("cofa_tx_telefoneGerente") <> "" Then
        txtTelefoneGerente.PromptInclude = False
        txtTelefoneGerente.Text = Adodc1.Recordset.Fields("cofa_tx_telefoneGerente")
        txtTelefoneGerente.PromptInclude = True
    End If
    If Adodc1.Recordset.Fields("cofa_tx_emailGerente") <> "" Then
        txtEmailGerente.Text = Adodc1.Recordset.Fields("cofa_tx_emailGerente")
    End If
    If Adodc1.Recordset.Fields("cofa_dt_baseReajuste") <> "" Then
        dtpBaseReajuste.Value = FunNulo(Adodc1.Recordset.Fields("cofa_dt_baseReajuste"))
    End If
    If Adodc1.Recordset.Fields("clausulaRenovacao") = "S" Then
        CboClausulaRenovacao.Text = "Sim"
    ElseIf Adodc1.Recordset.Fields("clausulaRenovacao") = "N" Then
        CboClausulaRenovacao.Text = "Não"
    Else
        CboClausulaRenovacao.ListIndex = 0
    End If
    
    txtAdm.Text = Format(Adodc1.Recordset.Fields("cofa_vl_taxaAdm"), "standard")
    CboGestor.BoundText = FunNulo(Adodc1.Recordset.Fields("func_cd_operador"))
    CboFilial.BoundText = FunNulo(Adodc1.Recordset.Fields("empr_cd_Filial"))
    CboGerente.BoundText = FunNulo(Adodc1.Recordset.Fields("cofa_cd_diretorResponsavel"))
    MskPcr.Text = FunNulo(Adodc1.Recordset.Fields("cere_cd_Estruturado"))
    CboPcr.BoundText = FunNulo(Adodc1.Recordset.Fields("cere_cd_Estruturado"))
    CboLC.BoundText = FunNulo(Adodc1.Recordset.Fields("leco_cd_codigo"))
    CboIdentificador.BoundText = FunNulo(Adodc1.Recordset.Fields("iden_cd_Projeto"))
    
    If Adodc1.Recordset.Fields("Retencao") = "N" Then
        OptSemRetencao.Value = Checked
    ElseIf Adodc1.Recordset.Fields("Retencao") = "S" Then
        OptComRetencao.Value = Checked
    End If
    If Adodc1.Recordset.Fields("RetencaoINSS") = "N" Then
        OptSemRetencaoINSS.Value = Checked
    ElseIf Adodc1.Recordset.Fields("RetencaoINSS") = "S" Then
        OptComRetencaoINSS.Value = Checked
    End If
    If Adodc1.Recordset.Fields("RetencaoPIS") = "N" Then
        OptSemRetencaoPIS.Value = Checked
    ElseIf Adodc1.Recordset.Fields("RetencaoPIS") = "S" Then
        OptComRetencaoPIS.Value = Checked
    End If
    If Adodc1.Recordset.Fields("RetencaoCOFINS") = "N" Then
        OptSemRetencaoCOFINS.Value = Checked
    ElseIf Adodc1.Recordset.Fields("RetencaoCOFINS") = "S" Then
        OptComRetencaoCOFINS.Value = Checked
    End If
    If Adodc1.Recordset.Fields("RetencaoCSLL") = "N" Then
        OptSemRetencaoCSLL.Value = Checked
    ElseIf Adodc1.Recordset.Fields("RetencaoCSLL") = "S" Then
        OptComRetencaoCSLL.Value = Checked
    End If
    If Adodc1.Recordset.Fields("RetencaoIRPJ") = "N" Then
        OptSemRetencaoIRPJ.Value = Checked
    ElseIf Adodc1.Recordset.Fields("RetencaoIRPJ") = "S" Then
        OptComRetencaoIRPJ.Value = Checked
    End If
    If Adodc1.Recordset.Fields("cofa_tp_PrazoEmissaoNF") = "U" Then
        OptPrazoEmissaoU.Value = True
    ElseIf Adodc1.Recordset.Fields("cofa_tp_PrazoEmissaoNF") = "F" Then
        OptPrazoEmissaoF.Value = True
    End If
    TxtPalavraChave.Text = FunNulo(Adodc1.Recordset.Fields("cofa_tx_palavraChave"))
    txtAcumulador.Text = FunNulo(Adodc1.Recordset.Fields("cofa_cd_Acumulador"))
    
    SubDesabilitaBotoes
    cboLocalizar.Enabled = False
    TDBGrid1.Enabled = False
    txtIdentificacao.SetFocus
    optPrazo.Value = True
    dtpInicioAditivo.Enabled = True
    dtpInicioAditivo.Value = Now
    dtpFimAditivo.Enabled = True
    dtpFimAditivo.Value = Now
    txtValorAditivo.Enabled = False
    txtValorAditivo.BackColor = &H8000000F
    ssDadosContrato.Tab = 0
    
    TelaContratos.MousePointer = vbDefault
    
    subLimpaVetor VFO_ADITIVOS, tdbgAditivo
    subLimpaVetor VFO_REAJUSTES, tdbgReajustes
  
    XGT_SQL = "SELECT adco_tx_numero, adco_tx_tipoadtivido, CASE WHEN adco_tx_tipoadtivido = 'P' THEN 'Prazo' WHEN adco_tx_tipoadtivido = 'V' THEN 'Valor'  ELSE 'Prazo e Valor' END adco_tx_descricaoadtivido, adco_vl_valorglobal, adco_dt_inicio, adco_dt_fim FROM AditivosContratos WHERE cofa_cd_Codigo = " & CStr(Adodc1.Recordset.Fields("cofa_cd_Codigo"))
    subCarregaVetor XGT_SQL, Array("adco_tx_numero", "adco_tx_tipoadtivido", "adco_tx_descricaoadtivido", "adco_vl_valorglobal", "adco_dt_inicio", "adco_dt_fim"), VFO_ADITIVOS, tdbgAditivo
    
    XGT_SQL = "SELECT reco_dt_reajuste, reco_vl_reajuste FROM ReajustesContratos WHERE cofa_cd_Codigo = " & CStr(Adodc1.Recordset.Fields("cofa_cd_Codigo"))
    subCarregaVetor XGT_SQL, Array("reco_dt_reajuste", "reco_vl_reajuste"), VFO_REAJUSTES, tdbgReajustes
        
    lblValorGlobal.Caption = Format$((CDbl(txtValor.Text) + funSomaColuna(VFO_ADITIVOS, 3)), "##,##0.00")
    SomaPercentual
    
End Sub
Private Sub CmdCancelar_Click()
  If Not FunTabelaVazia(Adodc1) Then Adodc1.Recordset.CancelUpdate
  PanBotoes.Enabled = True
  PanContratos.Visible = False
  SubHabilitaBotoes
  CmdConfirmar.Caption = "Confirmar"
  cboLocalizar.Enabled = True
  subLimpaVetor VFO_ADITIVOS, tdbgAditivo
  
  TDBGrid1.Enabled = True
  TDBGrid1.SetFocus
  
End Sub

Private Sub CmdConfirmar_Click()
  Dim XLT_SQL As String
  Dim ResExiste As ADODB.Recordset
  
  On Error GoTo MostraErro
  
  'verificar preenchimento dos campos obrigatórios
   If txtIdentificacao.Text = "" Then
    MsgBox "O preenchimento da identificação do contrato é obrigatória.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
    If MskPcr.Text = "" Then
    MsgBox "O preenchimento do Nº do Centro de custo é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If CboPcr.Text = "" Then
    MsgBox "O preenchimento do Centro de custo é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If TxtContrato.Text = "" Then
    MsgBox "O preenchimento do Nº do contratos é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If TxtProposta.Text = "" Then
    MsgBox "O preenchimento do Nº da Proposta é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If CboFornecedor.Text = "" Then
    MsgBox "O preenchimento do Cliente é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If TxtDescricao.Text = "" Then
    MsgBox "O preenchimento da Descrição é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If CboGestor.Text = "" Then
    MsgBox "O preenchimento do Gerente é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If CboGerente.Text = "" Then
    MsgBox "O preenchimento do Diretor responsável é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If CboAreaAtuacao.Text = "" Then
    MsgBox "O preenchimento da Área de Atuação é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If CboTipoContrato.Text = "" Then
    MsgBox "O preenchimento do Tipo de Contrato é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If txtValor.Text = "" Then
    MsgBox "O preenchimento do Valor é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If txtAdm.Text = "" Then
    MsgBox "O preenchimento do Percentual de Admnistração é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If CboClausulaRenovacao.Text = "Sim" Then
        clausulaRenovacao = 1
  Else
        clausulaRenovacao = 0
  End If
  If CboDiaFechamento.Text = "" Then
    MsgBox "O preenchimento do Dia de Fechamento é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If IsNull(DtpInicio.Value) Then
    MsgBox "O preenchimento da Data Inicío é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If IsNull(DtpFim.Value) Then
    MsgBox "O preenchimento da Data Fim é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If CboLC.Text = "" Then
    MsgBox "O preenchimento do Item L.C é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  If CboIdentificador.Text = "" Then
    MsgBox "O preenchimento do Identificador é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
    Exit Sub
  End If
  
  'Inicia a gravação / alteração
  Conexao.BeginTrans
    If PanContratos.Tag = "I" Then
        XLT_SQL = "INSERT INTO ContratosFats "
        XLT_SQL = XLT_SQL & "(cofa_tx_identificacao, cofa_tx_Contrato,  cofa_tx_Proposta,  focl_cd_forncli,  cofa_tx_Descricao,  cofa_vl_valor,  cofa_vl_ISS,  cofa_vl_INSS,  cofa_bl_retencaoINSS,  cofa_vl_PIS,  cofa_bl_retencaoPIS,  cofa_vl_COFINS,  cofa_bl_retencaoCOFINS,  cofa_vl_CSLL,  cofa_bl_retencaoCSLL,  cofa_vl_IRPJ,  cofa_bl_retencaoIRPJ,  cofa_dt_inicio,  cofa_dt_fim,  empr_cd_empresa, cofa_vl_percentualLucro,  func_cd_operador, cofa_tx_areaAtuacao, cofa_tx_tipoContrato, cofa_cd_diretorResponsavel, cofa_vl_clausulaRenovacao, cofa_tx_nomeFiscal, cofa_tx_telefoneFiscal, cofa_tx_EmailFiscal, cofa_tx_nomePreposto, cofa_tx_telefonePreposto, cofa_tx_emailPreposto, cofa_tx_nomeGerente, cofa_tx_telefoneGerente, cofa_tx_emailGerente, cofa_dt_baseReajuste, cofa_vl_diaFechamento, cofa_vl_taxaAdm, cere_cd_Pcr, leco_cd_codigo, iden_cd_Projeto, cofa_bl_retencao, cofa_tx_palavraChave, empr_cd_Filial, cofa_vl_GarantiaContrato, cnsc_cd_CnaeSubClasse, cofa_tx_PrefeituraEmissao "
        XLT_SQL = XLT_SQL & ", cofa_tx_LocalPrestacaoServico, cofa_tx_ISSDevido, cofa_tx_TextoParaNF, cofa_tx_PrazoEmissaoNF, cofa_tp_PrazoEmissaoNF, cofa_cd_Acumulador)"
        XLT_SQL = XLT_SQL & "VALUES"
        XLT_SQL = XLT_SQL & "(@cofa_tx_Identificacao, @cofa_tx_Contrato, @cofa_tx_Proposta, @focl_cd_forncli, @cofa_tx_Descricao, @cofa_vl_valor, @cofa_vl_ISS, @cofa_vl_INSS, @cofa_bl_retencaoINSS, @cofa_vl_PIS, @cofa_bl_retencaoPIS, @cofa_vl_COFINS, @cofa_bl_retencaoCOFINS, @cofa_vl_CSLL, @cofa_bl_retencaoCSLL, @cofa_vl_IRPJ, @cofa_bl_retencaoIRPJ, @cofa_dt_inicio, @cofa_dt_fim, @empr_cd_empresa, @cofa_vl_percentualLucro, @func_cd_operador, @cofa_tx_areaAtuacao, @cofa_tx_tipoContrato, @cofa_cd_diretorResponsavel, @cofa_vl_clausulaRenovacao, @cofa_tx_nomeFiscal, @cofa_tx_telefoneFiscal, @cofa_tx_EmailFiscal, @cofa_tx_nomePreposto, @cofa_tx_telefonePreposto, @cofa_tx_emailPreposto, @cofa_tx_nomeGerente, @cofa_tx_telefoneGerente, @cofa_tx_emailGerente, @cofa_dt_baseReajuste, @cofa_vl_diaFechamento, @cofa_vl_taxaAdm, @cere_cd_Pcr, @leco_cd_codigo, @iden_cd_Projeto, @cofa_bl_retencao, @cofa_tx_palavraChave, @empr_cd_Filial, @cofa_vl_GarantiaContrato, @cnsc_cd_CnaeSubClasse, @cofa_tx_PrefeituraEmissao "
        XLT_SQL = XLT_SQL & ", @cofa_tx_LocalPrestacaoServico, @cofa_tx_ISSDevido, @cofa_tx_TextoParaNF, @cofa_tx_PrazoEmissaoNF, @cofa_tp_PrazoEmissaoNF, @cofa_cd_Acumulador)"
        
        MdiPrincipal.BarraStatus.Panels(3).Text = CStr((Adodc1.Recordset.RecordCount + 1)) & "/" & CStr((Adodc1.Recordset.RecordCount + 1))
  Else
  
        XLT_SQL = "UPDATE ContratosFats SET "
        XLT_SQL = XLT_SQL & "cofa_tx_Identificacao = @cofa_tx_Identificacao, "
        XLT_SQL = XLT_SQL & "cofa_tx_Contrato = @cofa_tx_Contrato, "
        XLT_SQL = XLT_SQL & "cofa_tx_Proposta = @cofa_tx_Proposta, "
        XLT_SQL = XLT_SQL & "focl_cd_forncli = @focl_cd_forncli, "
        XLT_SQL = XLT_SQL & "cofa_tx_Descricao = @cofa_tx_Descricao, "
        XLT_SQL = XLT_SQL & "cofa_vl_valor = @cofa_vl_valor, "
        XLT_SQL = XLT_SQL & "cofa_vl_ISS = @cofa_vl_ISS, "
        XLT_SQL = XLT_SQL & "cofa_vl_INSS = @cofa_vl_INSS, "
        XLT_SQL = XLT_SQL & "cofa_bl_retencaoINSS = @cofa_bl_retencaoINSS, "
        XLT_SQL = XLT_SQL & "cofa_vl_PIS = @cofa_vl_PIS, "
        XLT_SQL = XLT_SQL & "cofa_bl_retencaoPIS = @cofa_bl_retencaoPIS, "
        XLT_SQL = XLT_SQL & "cofa_vl_COFINS = @cofa_vl_COFINS, "
        XLT_SQL = XLT_SQL & "cofa_bl_retencaoCOFINS = @cofa_bl_retencaoCOFINS, "
        XLT_SQL = XLT_SQL & "cofa_vl_CSLL = @cofa_vl_CSLL, "
        XLT_SQL = XLT_SQL & "cofa_bl_retencaoCSLL = @cofa_bl_retencaoCSLL, "
        XLT_SQL = XLT_SQL & "cofa_vl_IRPJ = @cofa_vl_IRPJ, "
        XLT_SQL = XLT_SQL & "cofa_bl_retencaoIRPJ = @cofa_bl_retencaoIRPJ, "
        XLT_SQL = XLT_SQL & "cofa_dt_inicio = @cofa_dt_inicio, "
        XLT_SQL = XLT_SQL & "cofa_dt_fim = @cofa_dt_fim, "
        XLT_SQL = XLT_SQL & "cofa_vl_percentualLucro = @cofa_vl_percentualLucro, "
        XLT_SQL = XLT_SQL & "func_cd_operador = @func_cd_operador, "
        XLT_SQL = XLT_SQL & "cofa_tx_areaAtuacao = @cofa_tx_areaAtuacao, "
        XLT_SQL = XLT_SQL & "cofa_tx_tipoContrato = @cofa_tx_tipoContrato, "
        XLT_SQL = XLT_SQL & "cofa_cd_diretorResponsavel = @cofa_cd_diretorResponsavel, "
        XLT_SQL = XLT_SQL & "cofa_vl_clausulaRenovacao = @cofa_vl_clausulaRenovacao, "
        XLT_SQL = XLT_SQL & "cofa_tx_nomeFiscal = @cofa_tx_nomeFiscal, "
        XLT_SQL = XLT_SQL & "cofa_tx_telefoneFiscal = @cofa_tx_telefoneFiscal, "
        XLT_SQL = XLT_SQL & "cofa_tx_EmailFiscal = @cofa_tx_EmailFiscal, "
        XLT_SQL = XLT_SQL & "cofa_tx_nomePreposto = @cofa_tx_nomePreposto, "
        XLT_SQL = XLT_SQL & "cofa_tx_telefonePreposto = @cofa_tx_telefonePreposto, "
        XLT_SQL = XLT_SQL & "cofa_tx_emailPreposto = @cofa_tx_emailPreposto, "
        XLT_SQL = XLT_SQL & "cofa_tx_nomeGerente = @cofa_tx_nomeGerente, "
        XLT_SQL = XLT_SQL & "cofa_tx_telefoneGerente = @cofa_tx_telefoneGerente, "
        XLT_SQL = XLT_SQL & "cofa_tx_emailGerente = @cofa_tx_emailGerente, "
        XLT_SQL = XLT_SQL & "cofa_dt_baseReajuste = @cofa_dt_baseReajuste, "
        XLT_SQL = XLT_SQL & "cofa_vl_diaFechamento = @cofa_vl_diaFechamento, "
        XLT_SQL = XLT_SQL & "cofa_vl_taxaAdm = @cofa_vl_taxaAdm, "
        XLT_SQL = XLT_SQL & "cere_cd_Pcr = @cere_cd_Pcr, "
        XLT_SQL = XLT_SQL & "leco_cd_codigo = @leco_cd_codigo, "
        XLT_SQL = XLT_SQL & "iden_cd_Projeto = @iden_cd_Projeto, "
        XLT_SQL = XLT_SQL & "cofa_bl_retencao = @cofa_bl_retencao, "
        XLT_SQL = XLT_SQL & "cofa_tx_palavraChave = @cofa_tx_palavraChave, "
        XLT_SQL = XLT_SQL & "empr_cd_Filial = @empr_cd_Filial, "
        XLT_SQL = XLT_SQL & "cofa_vl_GarantiaContrato = @cofa_vl_GarantiaContrato, "
        XLT_SQL = XLT_SQL & "cnsc_cd_CnaeSubClasse = @cnsc_cd_CnaeSubClasse, "
        XLT_SQL = XLT_SQL & "cofa_tx_PrefeituraEmissao = @cofa_tx_PrefeituraEmissao, "
        XLT_SQL = XLT_SQL & "cofa_tx_LocalPrestacaoServico = @cofa_tx_LocalPrestacaoServico, "
        XLT_SQL = XLT_SQL & "cofa_tx_ISSDevido = @cofa_tx_ISSDevido, "
        XLT_SQL = XLT_SQL & "cofa_tx_TextoParaNF = @cofa_tx_TextoParaNF, "
        XLT_SQL = XLT_SQL & "cofa_tx_PrazoEmissaoNF = @cofa_tx_PrazoEmissaoNF, "
        XLT_SQL = XLT_SQL & "cofa_tp_PrazoEmissaoNF = @cofa_tp_PrazoEmissaoNF, "
        XLT_SQL = XLT_SQL & "cofa_cd_Acumulador = @cofa_cd_Acumulador "
        XLT_SQL = XLT_SQL & " WHERE cofa_cd_Codigo = " & PanContratos.Tag
  End If
  
  If txtTelefoneFiscal.Text = "(__) ____-____" Then
        txtTelefoneFiscal.PromptInclude = True
        txtTelefoneFiscal.PromptInclude = False
        txtTelefonePreposto.Mask = ""
        txtTelefoneFiscal.Text = ""
  End If
  If txtTelefonePreposto.Text = "(__) ____-____" Then
        txtTelefonePreposto.PromptInclude = True
        txtTelefonePreposto.PromptInclude = False
        txtTelefonePreposto.Mask = ""
        txtTelefonePreposto.Text = ""
  End If
  If txtTelefoneGerente.Text = "(__) ____-____" Then
        txtTelefoneGerente.PromptInclude = True
        txtTelefoneGerente.PromptInclude = False
        txtTelefoneGerente.Mask = ""
        txtTelefoneGerente.Text = ""
  End If
  XLT_SQL = Replace(XLT_SQL, "@empr_cd_empresa", CStr(PCodEmpresa))
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_Identificacao", "'" & txtIdentificacao.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_Contrato", "'" & TxtContrato.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_Proposta", "'" & TxtProposta.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@focl_cd_forncli", CboFornecedor.BoundText)
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_Descricao", "'" & TxtDescricao.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_vl_valor", FunTrataFloat(FunNulo(txtValor.Text)))
  'XLT_SQL = Replace(XLT_SQL, "@cofa_vl_ISS", IIf(TxtISS.Text = "", FunNulo(TxtISS.Text), FunTrataFloat(TxtISS.Text)))
  XLT_SQL = Replace(XLT_SQL, "@cofa_vl_ISS", FunTrataFloat(FunNulo(TxtISS.Text)))
  'XLT_SQL = Replace(XLT_SQL, "@cofa_vl_INSS", IIf(TxtINSS.Text = "", FunNulo(TxtINSS.Text), FunTrataFloat(TxtINSS.Text)))
  XLT_SQL = Replace(XLT_SQL, "@cofa_vl_INSS", FunTrataFloat(FunNulo(TxtINSS.Text)))
  XLT_SQL = Replace(XLT_SQL, "@cofa_bl_retencaoINSS", IIf(OptSemRetencaoINSS.Value = True, 0, 1))
  'XLT_SQL = Replace(XLT_SQL, "@cofa_vl_PIS", IIf(TxtPIS.Text = "", FunNulo(TxtPIS.Text), FunTrataFloat(TxtPIS.Text)))
  XLT_SQL = Replace(XLT_SQL, "@cofa_vl_PIS", FunTrataFloat(FunNulo(TxtPIS.Text)))
  XLT_SQL = Replace(XLT_SQL, "@cofa_bl_retencaoPIS", IIf(OptSemRetencaoPIS.Value = True, 0, 1))
  'XLT_SQL = Replace(XLT_SQL, "@cofa_vl_COFINS", IIf(TxtCOFINS.Text, FunNulo(TxtCOFINS.Text), FunTrataFloat(TxtCOFINS.Text)))
  XLT_SQL = Replace(XLT_SQL, "@cofa_vl_COFINS", FunTrataFloat(FunNulo(TxtCOFINS.Text)))
  XLT_SQL = Replace(XLT_SQL, "@cofa_bl_retencaoCOFINS", IIf(OptSemRetencaoCOFINS.Value = True, 0, 1))
  'XLT_SQL = Replace(XLT_SQL, "@cofa_vl_CSLL", IIf(TxtCSLL.Text = "", FunNulo(TxtCSLL.Text), FunTrataFloat(TxtCSLL.Text)))
  XLT_SQL = Replace(XLT_SQL, "@cofa_vl_CSLL", FunTrataFloat(FunNulo(TxtCSLL.Text)))
  XLT_SQL = Replace(XLT_SQL, "@cofa_bl_retencaoCSLL", IIf(OptSemRetencaoCSLL.Value = True, 0, 1))
  'XLT_SQL = Replace(XLT_SQL, "@cofa_vl_IRPJ", IIf(TxtIRPJ.Text = "", FunNulo(TxtIRPJ.Text), FunTrataFloat(TxtIRPJ.Text)))
  XLT_SQL = Replace(XLT_SQL, "@cofa_vl_IRPJ", FunTrataFloat(FunNulo(TxtIRPJ.Text)))
  XLT_SQL = Replace(XLT_SQL, "@cofa_bl_retencaoIRPJ", IIf(OptSemRetencaoIRPJ.Value = True, 0, 1))
  XLT_SQL = Replace(XLT_SQL, "@cofa_dt_inicio", FunNuloData(DtpInicio.Value, NomeSgbd))
  XLT_SQL = Replace(XLT_SQL, "@cofa_dt_fim", FunNuloData(DtpFim.Value, NomeSgbd))
  XLT_SQL = Replace(XLT_SQL, "@cofa_vl_percentualLucro", FunTrataFloat(txtPercentualLucro.Text))
  XLT_SQL = Replace(XLT_SQL, "@cofa_vl_GarantiaContrato", FunTrataFloat(TxtPercentualGarantia.Text))
  XLT_SQL = Replace(XLT_SQL, "@func_cd_operador", FunNuloBanco(CboGestor.BoundText))
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_areaAtuacao", "'" & CboAreaAtuacao.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_tipoContrato", "'" & CboTipoContrato.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_cd_diretorResponsavel", CboGerente.BoundText)
  XLT_SQL = Replace(XLT_SQL, "@cofa_vl_clausulaRenovacao", clausulaRenovacao)
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_nomeFiscal", "'" & txtNomeFiscal.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_telefoneFiscal", "'" & txtTelefoneFiscal.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_EmailFiscal", "'" & txtEmailFiscal.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_nomePreposto", "'" & txtNomePreposto.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_telefonePreposto", "'" & txtTelefonePreposto.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_emailPreposto", "'" & txtEmailPreposto.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_nomeGerente", "'" & txtNomeGerente.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_telefoneGerente", "'" & txtTelefoneGerente.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_emailGerente", "'" & txtEmailGerente.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_dt_baseReajuste", FunNuloData(dtpBaseReajuste.Value, NomeSgbd))
  XLT_SQL = Replace(XLT_SQL, "@cofa_vl_diaFechamento", FunNuloBanco(CboDiaFechamento.Text))
  XLT_SQL = Replace(XLT_SQL, "@cofa_vl_taxaAdm", FunTrataFloat(txtAdm.Text))
  XLT_SQL = Replace(XLT_SQL, "@cere_cd_Pcr", funNuloString(DatPcr.Recordset("cere_cd_Pcr").Value))
  XLT_SQL = Replace(XLT_SQL, "@leco_cd_codigo", FunNuloBanco(CboLC.BoundText))
  XLT_SQL = Replace(XLT_SQL, "@iden_cd_Projeto", FunNuloBanco(CboIdentificador.BoundText))
  XLT_SQL = Replace(XLT_SQL, "@cofa_bl_retencao", IIf(OptSemRetencao.Value = True, 0, 1))
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_palavraChave", "'" & TxtPalavraChave.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@empr_cd_Filial", FunNuloBanco(CboFilial.BoundText))
  XLT_SQL = Replace(XLT_SQL, "@cnsc_cd_CnaeSubClasse", FunNuloBanco(CboCNAE.BoundText))
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_PrefeituraEmissao", "'" & TxtPrefeituraEmissao.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_LocalPrestacaoServico", "'" & TxtLocalPrestacaoServico.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_ISSDevido", "'" & TxtISSDevido.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_TextoParaNF", "'" & TxtTextoNF.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_tx_PrazoEmissaoNF", "'" & TxtPrazoEmissaoNF.Text & "'")
  XLT_SQL = Replace(XLT_SQL, "@cofa_tp_PrazoEmissaoNF", IIf(OptPrazoEmissaoU.Value = True, "'" & "U" & "'", "'" & "F" & "'"))
  XLT_SQL = Replace(XLT_SQL, "@cofa_cd_Acumulador", "'" & txtAcumulador.Text & "'")
  Conexao.Execute XLT_SQL
  
  Conexao.Execute "DELETE FROM AditivosContratos WHERE cofa_cd_codigo = " & CStr(Adodc1.Recordset.Fields("cofa_cd_Codigo"))
  Conexao.Execute "DELETE FROM ReajustesContratos WHERE cofa_cd_codigo = " & CStr(Adodc1.Recordset.Fields("cofa_cd_Codigo"))
  
  GravaVetor "AditivosContratos", "adco_tx_numero, adco_tx_tipoadtivido, adco_vl_valorglobal, adco_dt_inicio, adco_dt_fim, cofa_cd_codigo", Array("T", "T", "N", "D", "D"), 5, Array(0, 1, 3, 4, 5), "" & Adodc1.Recordset.Fields("cofa_cd_Codigo") & "", VFO_ADITIVOS, tdbgAditivo
  GravaVetor "ReajustesContratos", "reco_dt_reajuste, reco_vl_reajuste, cofa_cd_codigo", Array("D", "N"), 2, Array(0, 1), "" & Adodc1.Recordset.Fields("cofa_cd_Codigo") & "", VFO_REAJUSTES, tdbgReajustes
   
  Conexao.CommitTrans
  
  
    txtIdentificacao.Text = ""
    TxtContrato.Text = ""
    TxtProposta.Text = ""
    CboFornecedor.Text = ""
    TxtDescricao.Text = ""
    txtValor.Text = ""
    TxtISS.Text = ""
    TxtINSS.Text = ""
    OptSemRetencaoINSS.Value = Checked
    TxtPIS.Text = ""
    OptSemRetencaoPIS.Value = Checked
    TxtCOFINS.Text = ""
    OptSemRetencaoCOFINS.Value = Checked
    TxtCSLL.Text = ""
    OptSemRetencaoCSLL.Value = Checked
    TxtIRPJ.Text = ""
    OptSemRetencaoIRPJ.Value = Checked
    DtpInicio.Value = ""
    DtpFim.Value = ""
    txtPercentualLucro.Text = ""
    TxtPercentualGarantia.Text = ""
    CboGestor.Text = ""
    CboGerente.Text = ""
    CboAreaAtuacao.ListIndex = 0
    CboClausulaRenovacao.ListIndex = 0
    CboTipoContrato.ListIndex = 0
    CboDiaFechamento.ListIndex = 0
    CboDiaFechamento.Text = ""
    dtpBaseReajuste.Value = ""
    txtNomeFiscal.Text = ""
    lblValorGlobal.Caption = ""
    txtTelefoneFiscal.Mask = ""
    txtTelefoneFiscal.Text = ""
    txtTelefoneFiscal.Mask = "(##) ####-####"
    txtEmailFiscal.Text = ""
    txtNomePreposto.Text = ""
    txtTelefonePreposto.Mask = ""
    txtTelefonePreposto.Text = ""
    txtTelefonePreposto.Mask = "(##) ####-####"
    txtEmailPreposto.Text = ""
    txtNomeGerente.Text = ""
    txtTelefoneGerente.Mask = ""
    txtTelefoneGerente.Text = ""
    txtTelefoneGerente.Mask = "(##) ####-####"
    txtEmailGerente.Text = ""
    dtpDataReajuste.Value = ""
    txtReajuste.Text = ""
    txtNumero.Text = ""
    txtValorAditivo.Text = ""
    dtpInicioAditivo.Value = ""
    dtpFimAditivo.Value = ""
    txtAdm.Text = ""
    lblReajusteAcumulado.Caption = "0,00%"
    CboPcr.Text = ""
    MskPcr.Text = ""
    OptSemRetencao.Value = Checked
    CboLC.Text = ""
    CboLC.BoundText = ""
    CboIdentificador.Text = ""
    CboIdentificador.BoundText = ""
    TxtPalavraChave.Text = ""
    CboFilial.BoundText = ""
    CboCNAE.BoundText = ""
    TxtPrefeituraEmissao.Text = ""
    TxtLocalPrestacaoServico.Text = ""
    TxtISSDevido.Text = ""
    TxtTextoNF.Text = ""
    TxtPrazoEmissaoNF.Text = ""
    txtAcumulador.Text = ""
    OptPrazoEmissaoU.Value = False
    OptPrazoEmissaoF.Value = False
    
  PanContratos.Visible = False
  PanContratos.Enabled = False
  PanBotoes.Enabled = True
  SubHabilitaBotoes
   
  cboLocalizar.Enabled = True
  subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
   
  If PanContratos.Tag <> "I" Then
    cboLocalizar.BoundText = PanContratos.Tag
    Adodc1.Recordset.bookmark = cboLocalizar.SelectedItem
  End If
  TDBGrid1.Enabled = True
  TDBGrid1.SetFocus
  Exit Sub
   
MostraErro:
  ' Enumera a coleção de erros e apresenta
  ' as propriedades de cada erro ocorrido
  For Each errLoop In Conexao.Errors
     StrError = "Error #" & errLoop.Number & vbCr & _
        "   " & errLoop.Description & vbCr & _
        "   (Source: " & errLoop.Source & ")" & vbCr & _
        "   (XLT_SQL State: " & errLoop.SQLState & ")" & vbCr & _
        "   (NativeError: " & errLoop.NativeError & ")" & vbCr

  MsgBox StrError, vbCritical + vbOKOnly, "ATENÇÃO !!!"
  Next

  Resume Next
 
End Sub

Private Sub CmdExcluiAditivo_Click()
        On Error GoTo TrataErro
    
        tdbgAditivo.Enabled = False
        If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
           subRemoveRegistroVetor VFO_ADITIVOS, tdbgAditivo
           If VFO_ADITIVOS(0, 0) <> Empty Then
                lblValorGlobal.Caption = Format$((CDbl(txtValor.Text) + funSomaColuna(VFO_ADITIVOS, 3)), "##,##0.00")
                CmdExcluiAditivo.Enabled = True
            Else
                CmdExcluiAditivo.Enabled = False
            End If
           lblValorGlobal.Caption = Format$((CDbl(txtValor.Text) + funSomaColuna(VFO_ADITIVOS, 3)), "##,##0.00")
           tdbgAditivo.Enabled = True
        End If
    
    Exit Sub
TrataErro:
    MsgBox "Erro. Entre em contato com o suporte", vbCritical, "Erro"
End Sub

Private Sub CmdExcluirReajuste_Click()

    On Error GoTo TrataErro
        tdbgReajustes.Enabled = False
        If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
           subRemoveRegistroVetor VFO_REAJUSTES, tdbgReajustes
           If VFO_REAJUSTES(0, 0) <> Empty Then
                CmdExcluiAditivo.Enabled = True
            Else
                CmdExcluiAditivo.Enabled = False
            End If
           tdbgReajustes.Enabled = True
           SomaPercentual
        End If
    
    Exit Sub
TrataErro:
    MsgBox "Erro. Entre em contato com o suporte", vbCritical, "Erro"

End Sub

Private Sub cmdExport_Click()
 Dim sLine As String
    Dim tmpFile As String
    Dim outFile As String
    Dim i As Integer
    
    ' Sets the Dialog Title to Save File
    CommonDialog1.DialogTitle = "Salvar arquivo"

    ' Sets the File List box to Text File and All Files
    CommonDialog1.Filter = "Arquivo CSV (*.csv)|*.csv"

    ' Set the default files type to Text File
    CommonDialog1.FilterIndex = 1

    ' Sets the flags - Hide Read only, prompt to overwrite, and path must exist
    CommonDialog1.Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist

    ' Set dialog box so an error occurs if the dialogbox is cancelled
    CommonDialog1.CancelError = True

    ' Enables error handling to catch cancel error
    On Error Resume Next
    ' display the dialog box
    CommonDialog1.ShowSave
    If Err Then
        ' This code runs if the dialog was cancelled
        Exit Sub
    End If
    
    'Call your export function
    outFile = CommonDialog1.FileName
    tmpFile = outFile & ".tmp"
    
    
    TDBGrid1.ExportToDelimitedFile tmpFile, , ";"
 
    Close tmpFile
    
    'Now use this to add the Headers (to a new file)
    Open tmpFile For Input As #1
    Open outFile For Output As #2
 
    'Write Headers
    For i = 0 To TDBGrid1.Columns.Count - 1
         If i = 0 And TDBGrid1.Columns(i).Visible Then
             sLine = Chr(34) & TDBGrid1.Columns(i).Caption & Chr(34)
         ElseIf TDBGrid1.Columns(i).Visible Then
             sLine = sLine & ";" & Chr(34) & TDBGrid1.Columns(i).Caption & Chr(34)
         End If
    Next
 
    Print #2, sLine

     'Write contents of original file
    Do Until EOF(1)
         Line Input #1, sLine
         Print #2, sLine
    Loop
 
    Close #1
    Close #2
 
    Kill tmpFile
          
    Screen.MousePointer = vbDefault
     
    MsgBox "Total exportado: " & Adodc1.Recordset.RecordCount & " registros", vbInformation, "Informação"
End Sub

Private Sub CmdImprimir_Click()
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Contratos")
End Sub

Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub


Private Sub CmdInsereAditivo_Click()

    Dim XLD_MENORDATA As Date
    Dim XLD_MAIORDATA As Date
    
    If IsNull(DtpFim) Then
        MsgBox "Final do contrato é obrigatório!", vbCritical, "CAMPO OBRIGATÓRIO"
        ssDadosContrato.Tab = 0
        DtpFim.SetFocus
        Exit Sub
    End If
   
   
    If (optValor.Value = True Or optPrazoValor.Value = True) Then
        If FunObrigatorioTXT(txtValorAditivo, "CAMPO OBRIGATÓRIO") Then
            ssDadosContrato.Tab = 1
            txtValorAditivo.SetFocus
            Exit Sub
        End If
    End If
    
    If (optPrazo.Value = True Or optPrazoValor.Value = True) Then
        If IsNull(dtpInicioAditivo) Then
            MsgBox "Início do Aditivo é obrigatório!", vbCritical, "CAMPO OBRIGATÓRIO"
            ssDadosContrato.Tab = 1
            dtpInicioAditivo.SetFocus
            Exit Sub
        End If
        
        If IsNull(dtpFimAditivo) Then
            MsgBox "Fim do Aditivo é obrigatório!", vbCritical, "CAMPO OBRIGATÓRIO"
            ssDadosContrato.Tab = 1
            dtpFimAditivo.SetFocus
            Exit Sub
        End If
        
        If dtpInicioAditivo.Value < DtpFim.Value Then
            MsgBox "Início do Aditivo deve ser maior que final do contrato!", vbCritical, "CAMPO OBRIGATÓRIO"
            ssDadosContrato.Tab = 1
            dtpInicioAditivo.SetFocus
            Exit Sub
        End If
        
        
        XLD_MENORDATA = CDate("01/01/2900")
        XLD_MAIORDATA = CDate("01/01/1900")
        Dim row As Long
        For row = VFO_ADITIVOS.LowerBound(1) To VFO_ADITIVOS.UpperBound(1)
            
            If IsDate(VFO_ADITIVOS(row, 4)) Then
                If (VFO_ADITIVOS(row, 4) < XLD_MENORDATA) Then
                    XLD_MENORDATA = VFO_ADITIVOS(row, 4)
                End If
            End If
            
            If IsDate(VFO_ADITIVOS(row, 5)) Then
                If (VFO_ADITIVOS(row, 5) > XLD_MAIORDATA) Then
                    XLD_MAIORDATA = VFO_ADITIVOS(row, 5)
                End If
            End If
        Next row
        
        If dtpInicioAditivo.Value < XLD_MAIORDATA Then
            MsgBox "Início do Aditivo tem que ser maior que o início do último aditivo!", vbCritical, "CAMPO OBRIGATÓRIO"
            ssDadosContrato.Tab = 1
            dtpInicioAditivo.SetFocus
            Exit Sub
        End If
        
        
        If dtpFimAditivo.Value <= dtpInicioAditivo.Value Then
            MsgBox "Fim  do Aditivo tem que ser menor que o início!", vbCritical, "CAMPO OBRIGATÓRIO"
            ssDadosContrato.Tab = 1
            dtpFimAditivo.SetFocus
            Exit Sub
        End If
    
    End If
    
    Dim xld_inicio As String
    Dim xld_final As String
    Dim xld_valor As String
    
    xld_inicio = IIf(optPrazo.Value = True Or optPrazoValor.Value = True, Format(dtpInicioAditivo.Value, "dd/MM/yyyy"), "")
    xld_final = IIf(optPrazo.Value = True Or optPrazoValor.Value = True, Format(dtpFimAditivo.Value, "dd/MM/yyyy"), "")
    xld_valor = txtValorAditivo.Text
    
    subInsereRegistroVetor Array(txtNumero.Text, IIf(optValor.Value = True, "V", IIf(optPrazo.Value = True, "P", "PV")), IIf(optValor.Value = True, "Valor", IIf(optPrazo.Value = True, "Prazo", "Prazo e Valor")), xld_valor, xld_inicio, xld_final), VFO_ADITIVOS, tdbgAditivo
        
    If VFO_ADITIVOS(0, 0) <> Empty Then
        lblValorGlobal.Caption = Format$((CDbl(txtValor.Text) + funSomaColuna(VFO_ADITIVOS, 3)), "##,##0.00")
        CmdExcluiAditivo.Enabled = True
    Else
        CmdExcluiAditivo.Enabled = False
    End If
    
    optPrazo.Value = True
    txtNumero.Text = ""
    txtValorAditivo.Text = ""
    
    tdbgAditivo.Enabled = True
   
    
End Sub

Private Sub CmdInserirReajuste_Click()

    Dim xld_dataReajuste As String
    Dim xld_Reajuste As String
    
    If IsNull(dtpDataReajuste) Then
        MsgBox "A data de reajuste é obrigatória!", vbCritical, "CAMPO OBRIGATÓRIO"
        ssDadosContrato.Tab = 2
        dtpDataReajuste.SetFocus
        Exit Sub
    End If
   
    If txtReajuste.Text = "" Then
        MsgBox "O valor do reajuste é obrigatório!", vbCritical, "CAMPO OBRIGATÓRIO"
        ssDadosContrato.Tab = 2
        txtReajuste.SetFocus
        Exit Sub
    End If
    
    xld_Reajuste = txtReajuste.Text
    xld_dataReajuste = Format(dtpDataReajuste.Value, "dd/MM/yyyy")
    
    subInsereRegistroVetor Array(xld_dataReajuste, xld_Reajuste), VFO_REAJUSTES, tdbgReajustes
    
    SomaPercentual
    txtReajuste.Text = ""
    dtpDataReajuste.Value = ""
    tdbgReajustes.Enabled = True

End Sub

Private Sub CmdLimparIdentif_Click()
    CboIdentificador.BoundText = 0
    CboIdentificador.Text = ""
End Sub

Private Sub cmdRelatorio_Click()
    
    Me.MousePointer = vbHourglass

    XGT_SELECAO = ""
    XGT_CONJUNCAO = ""
    
    'Contrato
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "CODIGO = " & Adodc1.Recordset.Fields("cofa_cd_Codigo")
    XGT_CONJUNCAO = " AND "
    
    'Filta a empresa ativa
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "CODIGO_EMPRESA = " & CStr(PCodEmpresa)
    
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFATRelContratos WHERE " & XGT_SELECAO)
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        Me.MousePointer = vbDefault
        Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)
        
    'Carrega os relatórios
    FrmVisRelatorios.Caption = "Relatório - Análise Tributária do Contrato de Prestação de Serviços"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelContratoFats.rpt")
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO

    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    Me.MousePointer = vbDefault
End Sub

Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub

Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub
Private Sub CmdOrdem_Click()
    
    SubDesabilitaBotoes
    
    Set Formulario = TelaContratos
    subTelaValoresGlobais "P"
    TelaOrdem.Show 1
    subTelaValoresGlobais "G"
    SubHabilitaBotoes
    
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ": "
    cboLocalizar.ListField = xLocalCampo
    cboLocalizar.Text = ""
    
    TDBGrid1.SetFocus
    
End Sub

Private Sub CmdOrdem_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Ordena os registros atuais da tabela"
End Sub

Private Sub CmdExcluir_Click()
    Dim XLO_NOTA As Object  'Verificar se existem notas vinculadas a este contrato
    Dim opcao As Integer
    
    SubDesabilitaBotoes
    
    opcao = MsgBox("Confirma Remoção do Registro ?", 273, "CUIDADO")
    
    If opcao = 1 Then  'Confirma exclusão
      On Error GoTo RotuloErro
      
      'Verificar se existem notas vinculadas a este contrato
      SubQOpenRecordset XLO_NOTA, "SELECT nofi_cd_NotaFiscal FROM NotasFiscais WHERE cofa_cd_codigo = " & Adodc1.Recordset.Fields("cofa_cd_codigo"), Estatico
      If Not XLO_NOTA.EOF Then
        MsgBox "Este contrato possui Notas Fiscais cadastradas. Não é possível excluí-lo.", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Sub
      End If
      XLO_NOTA.Close
      
      Conexao.BeginTrans
      Conexao.Execute "DELETE FROM ReajustesContratos WHERE cofa_cd_codigo = " & Adodc1.Recordset.Fields("cofa_cd_codigo")
      Conexao.Execute "DELETE FROM AditivosContratos WHERE cofa_cd_codigo = " & Adodc1.Recordset.Fields("cofa_cd_codigo")
      Conexao.Execute "DELETE FROM ContratosFATS WHERE cofa_cd_codigo = " & Adodc1.Recordset.Fields("cofa_cd_codigo")
      Conexao.CommitTrans
       
      subrecarregadadosNV Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
      MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
      
      If ContFil <> 0 Then
         subContaReg Adodc1
      End If
      
      SubHabilitaBotoes
      
      If FunTabelaVazia(Adodc1) = True Then
         CmdAlterar.Enabled = False
         CmdExcluir.Enabled = False
         CmdImprimir.Enabled = False
         CmdOrdem.Enabled = False
      End If
       
    Else
       SubHabilitaBotoes
    End If
       
    cboLocalizar.Text = ""
    TDBGrid1.SetFocus
    TDBGrid1.Col = 0
    
    Exit Sub
    
RotuloErro:
   Conexao.RollbackTrans
    If Err.Number = -2147467259 Then
      MsgBox "Esse Contrato não pode ser excluído pois já possui algum registro relacionado!", vbCritical, "ATENÇÃO"
    End If
    SubHabilitaBotoes
End Sub
Private Sub CmdExcluir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Remove da tabela o registro selecionado"
End Sub

Private Sub CmdInserir_Click()
    TelaContratos.MousePointer = vbHourglass
    PanBotoes.Enabled = False
    PanContratos.Enabled = True
    PanContratos.Tag = "I"
    PanContratos.Top = (TDBGrid1.Height - PanContratos.Height) / 2
    PanContratos.Left = (TDBGrid1.Width - PanContratos.Width) / 2
    PanContratos.Caption = " Inserção de Contratos"
    PanContratos.Visible = True
    
    txtIdentificacao.Text = ""
    TxtContrato.Text = ""
    TxtProposta.Text = ""
    CboFornecedor.Text = ""
    TxtDescricao.Text = ""
    txtValor.Text = ""
    TxtISS.Text = ""
    TxtINSS.Text = ""
    OptSemRetencaoINSS.Value = Checked
    TxtPIS.Text = ""
    OptSemRetencaoPIS.Value = Checked
    TxtCOFINS.Text = ""
    OptSemRetencaoCOFINS.Value = Checked
    TxtCSLL.Text = ""
    OptSemRetencaoCSLL.Value = Checked
    TxtIRPJ.Text = ""
    OptSemRetencaoIRPJ.Value = Checked
    DtpInicio.Value = ""
    DtpFim.Value = ""
    txtPercentualLucro.Text = ""
    TxtPercentualGarantia.Text = ""
    CboGestor.Text = ""
    CboGerente.Text = ""
    CboAreaAtuacao.ListIndex = 0
    CboClausulaRenovacao.ListIndex = 0
    CboTipoContrato.ListIndex = 0
    CboDiaFechamento.ListIndex = 0
    dtpBaseReajuste.Value = ""
    txtNomeFiscal.Text = ""
    lblValorGlobal.Caption = ""
    txtTelefoneFiscal.Mask = ""
    txtTelefoneFiscal.Text = ""
    txtTelefoneFiscal.Mask = "(##) ####-####"
    txtEmailFiscal.Text = ""
    txtNomePreposto.Text = ""
    txtTelefonePreposto.Mask = ""
    txtTelefonePreposto.Text = ""
    txtTelefonePreposto.Mask = "(##) ####-####"
    txtEmailPreposto.Text = ""
    txtNomeGerente.Text = ""
    txtTelefoneGerente.Mask = ""
    txtTelefoneGerente.Text = ""
    txtTelefoneGerente.Mask = "(##) ####-####"
    txtEmailGerente.Text = ""
    dtpDataReajuste.Value = ""
    txtReajuste.Text = ""
    txtNumero.Text = ""
    txtValorAditivo.Text = ""
    dtpInicioAditivo.Value = ""
    dtpFimAditivo.Value = ""
    txtAdm.Text = ""
    lblReajusteAcumulado.Caption = "0,00%"
    CboPcr.Text = ""
    MskPcr.Text = ""
    OptSemRetencao.Value = Checked
    CboLC.Text = ""
    CboLC.BoundText = ""
    CboIdentificador.Text = ""
    CboIdentificador.BoundText = ""
    CboFilial.BoundText = ""
    TxtPalavraChave.Text = ""
    CboCNAE.BoundText = ""
    TxtPrefeituraEmissao.Text = ""
    TxtLocalPrestacaoServico.Text = ""
    TxtISSDevido.Text = ""
    TxtTextoNF.Text = ""
    TxtPrazoEmissaoNF.Text = ""
    txtAcumulador.Text = ""
    OptPrazoEmissaoU.Value = False
    OptPrazoEmissaoF.Value = False
    
    subLimpaVetor VFO_ADITIVOS, tdbgAditivo
    subLimpaVetor VFO_REAJUSTES, tdbgReajustes
    
    SubDesabilitaBotoes
    cboLocalizar.BoundText = ""
    cboLocalizar.Enabled = False
    TDBGrid1.Enabled = False
    txtIdentificacao.SetFocus
    TelaContratos.MousePointer = vbDefault
    ssDadosContrato.Tab = 0
End Sub

Private Sub CmdInserir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
End Sub

Private Sub optPrazo_Click()
    If (optPrazo.Value = True) Then
        dtpInicioAditivo.Enabled = True
        dtpInicioAditivo.CheckBox = True
        dtpFimAditivo.Enabled = True
        dtpFimAditivo.CheckBox = True
        txtValorAditivo.Enabled = False
        txtValorAditivo.BackColor = &H8000000F
    End If

End Sub

Private Sub optPrazoValor_Click()
    If (optPrazoValor.Value = True) Then
        dtpInicioAditivo.Enabled = True
        dtpInicioAditivo.CheckBox = True
        dtpFimAditivo.Enabled = True
        dtpFimAditivo.CheckBox = True
        txtValorAditivo.Enabled = True
        txtValorAditivo.BackColor = &H80000005
    End If
End Sub

Private Sub optValor_Click()
    If (optValor.Value = True) Then
        dtpInicioAditivo.CheckBox = False
        dtpInicioAditivo.Enabled = False
        dtpFimAditivo.CheckBox = False
        dtpFimAditivo.Enabled = False
        txtValorAditivo.Enabled = True
        txtValorAditivo.BackColor = &H80000005
    End If
End Sub

Private Sub TDBGrid1_DblClick()
    If Adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    cboLocalizar.Text = ""
    If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
        Set Formulario = TelaContratos
        subTelaValoresGlobais "P"
        FunExecutaFiltro Adodc1, Formulario, x
        subTelaValoresGlobais "G"
    End If
    
    SubHabilitaBotoes
    
    If FunTabelaVazia(Adodc1) = True Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False 'Desabilita o botão Excluir
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
    End If
   
End Sub

Private Sub Form_Activate()
  Set Formulario = TelaContratos
  If Not PRIMEIRAVEZ Then
      subTelaValoresGlobais "P"
  End If
  
  PRIMEIRAVEZ = False
  
  MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub

Private Sub Form_Load()
    Dim XLO_EMPRESA As Object

    Set Formulario = TelaContratos
    
    Call subAjustaTelaContratos
    
    dtpInicioAditivo.CheckBox = True
    dtpInicioAditivo.Enabled = True
    dtpFimAditivo.CheckBox = True
    dtpFimAditivo.Enabled = True
    txtValorAditivo.Enabled = True
    txtValorAditivo.BackColor = &H80000005
    OptSemRetencao.Value = Checked
    OptSemRetencaoINSS.Value = Checked
    OptSemRetencaoPIS.Value = Checked
    OptSemRetencaoCOFINS.Value = Checked
    OptSemRetencaoCSLL.Value = Checked
    OptSemRetencaoIRPJ.Value = Checked
    OptPrazoEmissaoU.Value = False
    OptPrazoEmissaoF.Value = False
    
    subManutencaoJanelasAtivas "I", "TelaContratos"
    
    Set VFO_ADITIVOS = New XArray
    
    VFO_ADITIVOS.ReDim 0, 0, 0, 5
    VFO_ADITIVOS.Clear
    tdbgAditivo.Array = VFO_ADITIVOS
    
    Set VFO_REAJUSTES = New XArray
    
    VFO_REAJUSTES.ReDim 0, 0, 0, 2
    VFO_REAJUSTES.Clear
    tdbgReajustes.Array = VFO_REAJUSTES

    subLimpaVetor VFO_ADITIVOS, tdbgAditivo
    subLimpaVetor VFO_REAJUSTES, tdbgReajustes
  
    XGT_SQL = "SELECT adco_tx_numero, adco_tx_tipoadtivido, CASE WHEN adco_tx_tipoadtivido = 'P' THEN 'Prazo' WHEN adco_tx_tipoadtivido = 'V' THEN 'Valor'  ELSE 'Prazo e Valor' END adco_tx_descricaoadtivido, adco_vl_valorglobal, adco_dt_inicio, adco_dt_fim FROM AditivosContratos WHERE cofa_cd_Codigo = -1"
    subCarregaVetor XGT_SQL, Array("adco_tx_numero", "adco_tx_tipoadtivido", "adco_tx_descricaoadtivido", "adco_vl_valorglobal", "adco_dt_inicio", "adco_dt_fim"), VFO_ADITIVOS, tdbgAditivo
    
    XGT_SQL = "SELECT reco_dt_reajuste, reco_vl_reajuste FROM ReajustesContratos WHERE cofa_cd_Codigo = -1"
    subCarregaVetor XGT_SQL, Array("reco_dt_reajuste", "reco_vl_reajuste"), VFO_REAJUSTES, tdbgReajustes
    
    subCarregaDadosNV Adodc1, "", "cofa_tx_Descricao", "", "SELECT * FROM ConsFatContratosFats WHERE empr_cd_empresa = " & PCodEmpresa
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM ConsGENFornCli WHERE focl_tx_classe = 'C' and empr_cd_empresa = " & PCodEmpresa & " ORDER BY focl_tx_razaosocial ", Estatico
    subConectarControleDadosNV DatGestor, "SELECT funcionarios.func_cd_operador, funcionarios.func_tx_nome FROM funcionarios INNER JOIN  FuncionarioEmpresa  ON FuncionarioEmpresa.func_cd_operador =  funcionarios.func_cd_operador WHERE FuncionarioEmpresa.empr_cd_empresa = " & CStr(PCodEmpresa) & "  ORDER BY funcionarios.func_tx_nome", Estatico
    
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " AND cere_tx_status = 'A' ORDER BY cere_cd_estruturado", Estatico
    
    subConectarControleDadosNV DatLC, "SELECT * FROM LeiComplementar ORDER BY leco_tx_item", Estatico
    
    subConectarControleDadosNV DatFilial, "SELECT * FROM Empresas WHERE empr_tx_CGC LIKE '%" & Mid(XGT_CGC, 1, 10) & "%' AND empr_tx_CGC <> '" & XGT_CGC & "'", Estatico
    
    subConectarControleDadosNV DatCNAE, "SELECT * FROM CONSCNAESubClasse WHERE empr_cd_empresa = " & PCodEmpresa & " ", Estatico
    
    subConectarControleDadosNV DatIdentificador, "SELECT *, iden_tx_Descricao + ' - ' + REPLACE(CONVERT(varchar, iden_vl_valor), '.', ',') Descricao FROM Identificadores ORDER BY iden_tx_descricao", Estatico
    
    If UCase(PCliente) = "QUALIDADOS" Then
        subConectarControleDadosNV DatDiretor, "SELECT funcionarios.func_cd_operador, funcionarios.func_tx_nome FROM funcionarios INNER JOIN  FuncionarioEmpresa  ON FuncionarioEmpresa.func_cd_operador =  funcionarios.func_cd_operador WHERE funcionarios.func_cd_Operador in (10, 17, 21, 22) and FuncionarioEmpresa.empr_cd_empresa = " & CStr(PCodEmpresa) & "  ORDER BY funcionarios.func_tx_nome", Estatico
    Else
        subConectarControleDadosNV DatDiretor, "SELECT funcionarios.func_cd_operador, funcionarios.func_tx_nome FROM funcionarios INNER JOIN  FuncionarioEmpresa  ON FuncionarioEmpresa.func_cd_operador =  funcionarios.func_cd_operador WHERE FuncionarioEmpresa.empr_cd_empresa = " & CStr(PCodEmpresa) & "  ORDER BY funcionarios.func_tx_nome", Estatico
    End If
    
    'Obter o percentual default de ISS
    SubQOpenRecordset XLO_EMPRESA, "SELECT empr_vl_PercentISS FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa, Estatico
    XLF_PERCENTISS = FunNuloVal(XLO_EMPRESA!empr_vl_PercentISS)
    XLO_EMPRESA.Close
    
    DtpInicio.Value = Format(Now, "dd/MM/yy")
    DtpFim.Value = Format(Now, "dd/MM/yy")
    
    SubHabilitaBotoes
    
    filtra_especial = True
    
    subTelaValoresGlobais "G"
    PRIMEIRAVEZ = True
    
    If FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdImprimir.Enabled = False
       CmdOrdem.Enabled = False
    End If

    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaContratos"
End Sub

Private Sub txtReajuste_KeyPress(KeyAscii As Integer)
  If KeyAscii = 46 Then KeyAscii = 44
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
End Sub

Private Sub txtReajuste_LostFocus()
  If IsNumeric(txtReajuste.Text) Then
    txtReajuste.Text = Format$(txtReajuste.Text, "##,##0.00")
  Else
    txtReajuste.Text = ""
  End If
End Sub

Private Sub TxtValorAditivo_KeyPress(KeyAscii As Integer)
  If KeyAscii = 46 Then KeyAscii = 44
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 And KeyAscii <> 45 Then
      KeyAscii = 0
  End If
End Sub

Private Sub TxtValorAditivo_LostFocus()
  If IsNumeric(txtValorAditivo.Text) Then
    txtValorAditivo.Text = Format$(txtValorAditivo.Text, "##,##0.00")
  Else
    txtValorAditivo.Text = ""
  End If
End Sub

Private Sub txtValor_KeyPress(KeyAscii As Integer)
  If KeyAscii = 46 Then KeyAscii = 44
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
End Sub

Private Sub TxtValor_LostFocus()
    If IsNumeric(txtValor.Text) Then
        txtValor.Text = Format$(txtValor.Text, "##,##0.00")
        lblValorGlobal.Caption = Format$((CDbl(txtValor.Text) + funSomaColuna(VFO_ADITIVOS, 3)), "##,##0.00")
    Else
        txtValor.Text = ""
    End If
End Sub

Private Sub txtISS_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtINSS_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtPIS_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtCOFINS_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtCSLL_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtIRPJ_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtISS_LostFocus()
    If IsNumeric(TxtISS.Text) Then
        TxtISS.Text = Format$(TxtISS.Text, "##,##0.00")
    Else
        TxtISS.Text = ""
    End If
End Sub

Private Sub txtINSS_LostFocus()
    If IsNumeric(TxtINSS.Text) Then
        TxtINSS.Text = Format$(TxtINSS.Text, "##,#0.00")
    Else
        TxtINSS.Text = ""
    End If
End Sub

Private Sub txtPIS_LostFocus()
    If IsNumeric(TxtPIS.Text) Then
        TxtPIS.Text = Format$(TxtPIS.Text, "##,#0.00")
    Else
        TxtPIS.Text = ""
    End If
End Sub

Private Sub txtCOFINS_LostFocus()
    If IsNumeric(TxtCOFINS.Text) Then
        TxtCOFINS.Text = Format$(TxtCOFINS.Text, "##,#0.00")
    Else
        TxtCOFINS.Text = ""
    End If
End Sub

Private Sub txtCSLL_LostFocus()
    If IsNumeric(TxtCSLL.Text) Then
        TxtCSLL.Text = Format$(TxtCSLL.Text, "##,#0.00")
    Else
        TxtCSLL.Text = ""
    End If
End Sub

Private Sub txtIRPJ_LostFocus()
    If IsNumeric(TxtIRPJ.Text) Then
        TxtIRPJ.Text = Format$(TxtIRPJ.Text, "##,#0.00")
    Else
        TxtIRPJ.Text = ""
    End If
End Sub

Private Sub txtPercentualLucro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub TxtPercentualGarantia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 46 Then KeyAscii = 44
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub

Private Sub txtPercentualLucro_LostFocus()
    If IsNumeric(txtPercentualLucro.Text) Then
        txtPercentualLucro.Text = Format$(txtPercentualLucro.Text, "0.00")
    Else
        txtPercentualLucro.Text = ""
    End If
End Sub

Private Sub TxtPercentualGarantia_LostFocus()
    If IsNumeric(TxtPercentualGarantia.Text) Then
        TxtPercentualGarantia.Text = Format$(TxtPercentualGarantia.Text, "0.00")
    Else
        TxtPercentualGarantia.Text = ""
    End If
End Sub

Private Sub TxtAcumulador_LostFocus()
    If IsNumeric(txtAcumulador.Text) Then
        txtAcumulador.Text = txtAcumulador
    Else
        txtAcumulador.Text = ""
    End If
End Sub

Private Sub txtEmailFiscal_LostFocus()
    ValidaEmail (txtEmailFiscal.Text)
End Sub

Private Sub txtEmailPreposto_LostFocus()
    ValidaEmail (txtEmailPreposto.Text)
End Sub

Private Function ValidaEmail(Email As String)
    Dim var As String
    
    var = InStr(1, Email, "@")
    If var = 0 Then ' Não é e-mail, já que não contém @
        MsgBox "Email inválido!"
    ElseIf InStr(1, Email, "@", 1) < 2 Then ' Não aceita email que no início só tenha dois caracteres ou menos
        MsgBox "Email inválido!"
    ElseIf InStrRev(Email, ".") < InStr(1, Email, "@", 1) + 2 Then 'Não aceita email mesmo com arroba que não tenha o .com ou outro tipo de domínio
        MsgBox "Email inválido!"
    End If
End Function

Private Sub SomaPercentual()
    Dim XLD_PERCENTUAL As Variant
    'Dim ValorAcumulado As Variant
    'XLD_PERCENTUAL = 0
    XLD_PERCENTUAL = 1
    tdbgReajustes.MoveFirst
    If VFO_REAJUSTES(0, 0) <> Empty Then
        While Not tdbgReajustes.EOF
            'XLD_PERCENTUAL = XLD_PERCENTUAL + CDbl(tdbgReajustes.Columns(1))
            XLD_PERCENTUAL = XLD_PERCENTUAL * (1 + (CDbl(tdbgReajustes.Columns(1)) / 100))
            tdbgReajustes.MoveNext
        Wend
    End If
    lblReajusteAcumulado.Caption = Format$((XLD_PERCENTUAL - 1) * 100, "##,##0.00") & "%"
End Sub

Private Sub MskPcr_GotFocus()
    Call subSelecionaMSK(MskPcr)
End Sub

Private Sub MskPcr_LostFocus()
    MskPcr.PromptInclude = False
    If MskPcr.Text <> "" Then
        If Len(MskPcr.Text) <> Len(pPCRmascara) And pPCRnivel = 1 Then
            MskPcr.Text = funFormataCCusto(MskPcr.Text)
        End If
    
        MskPcr.Mask = pPCRmascara
        MskPcr.PromptInclude = True
        CboPcr.BoundText = MskPcr.Text
        If CboPcr.Text = "" Then
            MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            'If MskPcr.Visible = True Then MskPcr.SetFocus
        End If
    End If
    MskPcr.PromptInclude = True
End Sub

Private Sub CmdLimparCR_Click()
    MskPcr.Mask = ""
    MskPcr.Text = ""
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    MskPcr.Mask = pPCRmascara
End Sub

Private Sub CboPcr_Change()
    Dim XLO_CHECAR As ADODB.Recordset
    If CboPcr.Text <> "" Then
        DatPcr.Recordset.bookmark = CboPcr.SelectedItem
        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPcr.BoundText = MskPcr.Text
            'CboPcr.SetFocus
            Exit Sub
        End If
     MskPcr.Text = CboPcr.BoundText
    End If
End Sub
