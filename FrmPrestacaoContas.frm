VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "TDBG7.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmPrestacaoContas 
   Caption         =   "Prestação de Contas de Adiantamentos Concedidos"
   ClientHeight    =   5340
   ClientLeft      =   45
   ClientTop       =   1710
   ClientWidth     =   9390
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   5340
   ScaleWidth      =   9390
   Begin Threed.SSCommand CmdGravar 
      Height          =   330
      Left            =   2655
      TabIndex        =   6
      Top             =   4950
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2408
      _ExtentY        =   582
      _StockProps     =   78
      Caption         =   "&Gravar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Enabled         =   0   'False
   End
   Begin Threed.SSCommand CmdDesistir 
      Height          =   330
      Left            =   5220
      TabIndex        =   7
      Top             =   4965
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2408
      _ExtentY        =   582
      _StockProps     =   78
      Caption         =   "&Sair"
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
   Begin Threed.SSPanel PanConjunto 
      Height          =   600
      Left            =   75
      TabIndex        =   53
      Top             =   120
      Width           =   9240
      _Version        =   65536
      _ExtentX        =   16298
      _ExtentY        =   1058
      _StockProps     =   15
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Begin MSAdodcLib.Adodc DatFornecedor 
         Height          =   330
         Left            =   1800
         Top             =   90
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
      Begin MSDataListLib.DataCombo CboFornecedor 
         Bindings        =   "FrmPrestacaoContas.frx":0000
         Height          =   315
         Left            =   1245
         TabIndex        =   1
         Top             =   130
         Width           =   4755
         _ExtentX        =   8387
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "focl_tx_fantasia"
         BoundColumn     =   "focl_cd_forncli"
         Text            =   ""
      End
      Begin VB.Label LblValorTotal 
         Alignment       =   1  'Right Justify
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   7350
         TabIndex        =   0
         Top             =   130
         Width           =   1515
      End
      Begin VB.Label Lblfornecedor 
         Caption         =   "Favorecido:"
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
         Left            =   180
         TabIndex        =   45
         Top             =   170
         Width           =   1080
      End
      Begin VB.Label LblValor 
         Alignment       =   1  'Right Justify
         Caption         =   "Saldo Atual:"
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
         Left            =   6135
         TabIndex        =   44
         Top             =   170
         Width           =   1155
      End
   End
   Begin Threed.SSPanel PnlPrestContas 
      Height          =   4095
      Left            =   75
      TabIndex        =   54
      Top             =   795
      Width           =   9240
      _Version        =   65536
      _ExtentX        =   16298
      _ExtentY        =   7223
      _StockProps     =   15
      Caption         =   "Despesas"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   0
      Enabled         =   0   'False
      Begin Threed.SSPanel PnlRestDevolucao 
         Height          =   3555
         Left            =   270
         TabIndex        =   58
         Top             =   420
         Visible         =   0   'False
         Width           =   8760
         _Version        =   65536
         _ExtentX        =   15452
         _ExtentY        =   6271
         _StockProps     =   15
         Caption         =   " Restituição"
         ForeColor       =   12582912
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
         FloodColor      =   0
         Alignment       =   0
         Begin VB.ComboBox CboTipoPagto2 
            Height          =   315
            ItemData        =   "FrmPrestacaoContas.frx":001C
            Left            =   1755
            List            =   "FrmPrestacaoContas.frx":0035
            Style           =   2  'Dropdown List
            TabIndex        =   12
            Top             =   1125
            Width           =   2625
         End
         Begin VB.ComboBox CboStatusrestdev 
            Height          =   315
            ItemData        =   "FrmPrestacaoContas.frx":008F
            Left            =   6570
            List            =   "FrmPrestacaoContas.frx":0099
            Style           =   2  'Dropdown List
            TabIndex        =   8
            Top             =   285
            Width           =   2040
         End
         Begin VB.ComboBox CboTipoPagto 
            Height          =   315
            ItemData        =   "FrmPrestacaoContas.frx":00B7
            Left            =   1755
            List            =   "FrmPrestacaoContas.frx":00D0
            Style           =   2  'Dropdown List
            TabIndex        =   13
            Top             =   1125
            Width           =   2625
         End
         Begin VB.TextBox TxtVlRestDev 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1755
            MaxLength       =   14
            TabIndex        =   9
            Top             =   705
            Width           =   1515
         End
         Begin VB.TextBox TxtDocPagto 
            Enabled         =   0   'False
            Height          =   315
            Left            =   6870
            TabIndex        =   14
            Top             =   1125
            Width           =   1725
         End
         Begin VB.CommandButton CmdSairRestDev 
            BackColor       =   &H00000000&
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
            Left            =   7455
            TabIndex        =   22
            Top             =   3135
            Width           =   1140
         End
         Begin VB.CommandButton CmdConfRestDev 
            BackColor       =   &H00000000&
            Caption         =   "&Confirmar"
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
            Left            =   6225
            TabIndex        =   21
            Top             =   3135
            Width           =   1140
         End
         Begin MSDataListLib.DataCombo CboHistoricoRestDev 
            Bindings        =   "FrmPrestacaoContas.frx":012A
            Height          =   315
            Left            =   1755
            TabIndex        =   16
            Top             =   1935
            Width           =   6870
            _ExtentX        =   12118
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            ListField       =   "hist_tx_descricao"
            BoundColumn     =   "hist_cd_codigo"
            Text            =   "CboHistoricoRestDev"
         End
         Begin MSAdodcLib.Adodc DatContaCorrente 
            Height          =   330
            Left            =   -1290
            Top             =   2445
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
            Caption         =   "DatContaCorrente"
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
         Begin MSAdodcLib.Adodc DatHistorico2 
            Height          =   330
            Left            =   -1305
            Top             =   3090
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
            Caption         =   "DatHistorico2"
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
         Begin MSMask.MaskEdBox MskConta2 
            Height          =   330
            Left            =   1755
            TabIndex        =   19
            Top             =   2730
            Width           =   870
            _ExtentX        =   1535
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo CboPlanoContas2 
            Bindings        =   "FrmPrestacaoContas.frx":0145
            Height          =   330
            Left            =   2670
            TabIndex        =   20
            Top             =   2730
            Width           =   5940
            _ExtentX        =   10478
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "plco_cd_codreduzido"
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
         Begin MSDataListLib.DataCombo CboCCorrente2 
            Bindings        =   "FrmPrestacaoContas.frx":015D
            Height          =   330
            Left            =   1755
            TabIndex        =   15
            Top             =   1530
            Width           =   6870
            _ExtentX        =   12118
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "coco_cd_codigo"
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
         Begin MSAdodcLib.Adodc DatConta2 
            Height          =   330
            Left            =   -1380
            Top             =   2145
            Visible         =   0   'False
            Width           =   1890
            _ExtentX        =   3334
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
            Caption         =   "DatConta2"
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
         Begin MSMask.MaskEdBox MskPcr2 
            Height          =   330
            Left            =   1755
            TabIndex        =   17
            Top             =   2325
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   20
            PromptChar      =   " "
         End
         Begin MSDataListLib.DataCombo CboPcr2 
            Bindings        =   "FrmPrestacaoContas.frx":017C
            Height          =   330
            Left            =   2670
            TabIndex        =   18
            Top             =   2325
            Width           =   5940
            _ExtentX        =   10478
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
         Begin MSComCtl2.DTPicker DtpVencRestDev 
            Height          =   315
            Left            =   4620
            TabIndex        =   10
            Top             =   705
            Width           =   1260
            _ExtentX        =   2223
            _ExtentY        =   556
            _Version        =   393216
            DateIsNull      =   -1  'True
            Format          =   24772609
            CurrentDate     =   37460
         End
         Begin MSComCtl2.DTPicker DtpPagRestDev 
            Height          =   315
            Left            =   7170
            TabIndex        =   11
            Top             =   705
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   24772609
            CurrentDate     =   37460
         End
         Begin VB.Label LblPagtoRestDev 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Pagamento:"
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
            Left            =   5625
            TabIndex        =   64
            Top             =   735
            Width           =   1455
         End
         Begin VB.Label LblCC2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Conta Contábil:"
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
            Left            =   360
            TabIndex        =   61
            Top             =   2775
            Width           =   1350
         End
         Begin VB.Label LblCR2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   15
            TabIndex        =   60
            Top             =   2385
            Width           =   1695
         End
         Begin VB.Label LblDocPagRec 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Doc. Pagamento:"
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
            Left            =   4680
            TabIndex        =   41
            Top             =   1170
            Width           =   2145
         End
         Begin VB.Label LblTipoPagamento 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BackStyle       =   0  'Transparent
            Caption         =   "Tipo Pagamento:"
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
            Left            =   75
            TabIndex        =   39
            Top             =   1170
            Width           =   1635
         End
         Begin VB.Label LblCCorrente 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            BackStyle       =   0  'Transparent
            Caption         =   "Conta Corrente:"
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
            Left            =   345
            TabIndex        =   38
            Top             =   1575
            Width           =   1365
         End
         Begin VB.Label LblStatus 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   5775
            TabIndex        =   42
            Top             =   315
            Width           =   765
         End
         Begin VB.Label LblVlRestDev 
            BackStyle       =   0  'Transparent
            Caption         =   "Valor:"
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
            Height          =   210
            Left            =   1200
            TabIndex        =   43
            Top             =   735
            Width           =   525
         End
         Begin VB.Label LblHistorico3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Histórico:"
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
            Left            =   825
            TabIndex        =   37
            Top             =   1980
            Width           =   885
         End
         Begin VB.Label LblVencRestDev 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Vencimento:"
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
            Left            =   3450
            TabIndex        =   40
            Top             =   735
            Width           =   1125
         End
      End
      Begin Threed.SSPanel PnlDespesa 
         Height          =   3135
         Left            =   315
         TabIndex        =   56
         Top             =   420
         Visible         =   0   'False
         Width           =   8655
         _Version        =   65536
         _ExtentX        =   15266
         _ExtentY        =   5530
         _StockProps     =   15
         Caption         =   "Cadastro de Despesas"
         ForeColor       =   12582912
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
         Begin MSAdodcLib.Adodc DatHistorico 
            Height          =   330
            Left            =   -1260
            Top             =   2745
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
            Caption         =   "DatHistorico"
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
         Begin VB.TextBox TxtVlDespesa 
            Height          =   315
            Left            =   6930
            MaxLength       =   14
            TabIndex        =   23
            Top             =   180
            Width           =   1560
         End
         Begin VB.CommandButton Botao_Conf 
            BackColor       =   &H00000000&
            Caption         =   "&Confirmar"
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
            Left            =   6180
            TabIndex        =   35
            Top             =   2685
            Width           =   1140
         End
         Begin VB.CommandButton CmdSairDespesas 
            BackColor       =   &H00000000&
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
            Left            =   7395
            TabIndex        =   36
            Top             =   2670
            Width           =   1140
         End
         Begin MSDataListLib.DataCombo CboHistorico 
            Bindings        =   "FrmPrestacaoContas.frx":0191
            Height          =   315
            Left            =   1800
            TabIndex        =   33
            Top             =   2205
            Width           =   6315
            _ExtentX        =   11139
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            ListField       =   "hist_tx_descricao"
            BoundColumn     =   "hist_cd_codigo"
            Text            =   "CboHistorico"
         End
         Begin MSAdodcLib.Adodc DatTipoDoc 
            Height          =   330
            Left            =   -1260
            Top             =   2400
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
            Caption         =   "DatTipoDoc"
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
         Begin MSDataListLib.DataCombo CboTipoDoc 
            Bindings        =   "FrmPrestacaoContas.frx":01AC
            Height          =   315
            Left            =   1800
            TabIndex        =   27
            Top             =   1005
            Width           =   4080
            _ExtentX        =   7197
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "tido_tx_descricao"
            BoundColumn     =   "tido_cd_tipodoc"
            Text            =   "CboTipoDoc"
         End
         Begin Threed.SSCommand CmdLimparHistorico 
            Height          =   330
            Left            =   8145
            TabIndex        =   34
            Top             =   2190
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmPrestacaoContas.frx":01C5
            Picture         =   "FrmPrestacaoContas.frx":0617
         End
         Begin MSMask.MaskEdBox MskConta 
            Height          =   330
            Left            =   1800
            TabIndex        =   31
            Top             =   1800
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo CboPlanoContas 
            Bindings        =   "FrmPrestacaoContas.frx":0729
            Height          =   330
            Left            =   2715
            TabIndex        =   32
            Top             =   1800
            Width           =   5820
            _ExtentX        =   10266
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "plco_cd_codreduzido"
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
         Begin MSMask.MaskEdBox MskNumdocumento 
            Height          =   315
            Left            =   7365
            TabIndex        =   28
            Top             =   1005
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   10
            PromptChar      =   " "
         End
         Begin MSAdodcLib.Adodc DatConta 
            Height          =   330
            Left            =   -1305
            Top             =   2085
            Visible         =   0   'False
            Width           =   1890
            _ExtentX        =   3334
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
            Caption         =   "DatConta"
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
         Begin MSMask.MaskEdBox MskPcr 
            Height          =   330
            Left            =   1815
            TabIndex        =   29
            Top             =   1395
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   20
            PromptChar      =   " "
         End
         Begin MSDataListLib.DataCombo CboPcr 
            Bindings        =   "FrmPrestacaoContas.frx":0740
            Height          =   330
            Left            =   2715
            TabIndex        =   30
            Top             =   1395
            Width           =   5805
            _ExtentX        =   10239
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
         Begin MSComCtl2.DTPicker DtpEntrada 
            Height          =   315
            Left            =   1800
            TabIndex        =   24
            Top             =   600
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            DateIsNull      =   -1  'True
            Format          =   24772609
            CurrentDate     =   37460
         End
         Begin MSComCtl2.DTPicker DtpEmissao 
            Height          =   315
            Left            =   4260
            TabIndex        =   25
            Top             =   600
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            _Version        =   393216
            DateIsNull      =   -1  'True
            Format          =   24772609
            CurrentDate     =   37460
         End
         Begin MSComCtl2.DTPicker DtpPagto 
            Height          =   315
            Left            =   7275
            TabIndex        =   26
            Top             =   600
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            DateIsNull      =   -1  'True
            Format          =   24772609
            CurrentDate     =   37460
         End
         Begin VB.Label LblNumDoc 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "Nº Documento:"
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
            Left            =   5925
            TabIndex        =   63
            Top             =   1005
            Width           =   1365
         End
         Begin VB.Label LblEmissão 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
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
            Height          =   255
            Left            =   3195
            TabIndex        =   62
            Top             =   630
            Width           =   1005
         End
         Begin VB.Label LblTipoDoc 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Tipo Documento:"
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
            Left            =   210
            TabIndex        =   49
            Top             =   1020
            Width           =   1515
         End
         Begin VB.Label LblEntrada 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Entrada:"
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
            TabIndex        =   52
            Top             =   630
            Width           =   1245
         End
         Begin VB.Label LblPagto 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Pagamento:"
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
            Left            =   6060
            TabIndex        =   51
            Top             =   630
            Width           =   1125
         End
         Begin VB.Label LblVlDespesas 
            BackStyle       =   0  'Transparent
            Caption         =   "Valor:"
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
            Left            =   6330
            TabIndex        =   50
            Top             =   210
            Width           =   555
         End
         Begin VB.Label LblHistorico2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Histórico:"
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
            Left            =   600
            TabIndex        =   46
            Top             =   2220
            Width           =   1125
         End
         Begin VB.Label LblPcr 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   30
            TabIndex        =   48
            Top             =   1425
            Width           =   1695
         End
         Begin VB.Label LblCC 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Conta Contábil:"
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
            Left            =   375
            TabIndex        =   47
            Top             =   1845
            Width           =   1350
         End
      End
      Begin TrueDBGrid70.TDBGrid TDBGrid1 
         Height          =   3015
         Left            =   75
         TabIndex        =   55
         Top             =   480
         Width           =   9090
         _ExtentX        =   16034
         _ExtentY        =   5318
         _LayoutType     =   4
         _RowHeight      =   26
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Entrada"
         Columns(0).DataField=   ""
         Columns(0).NumberFormat=   "dd/mm/yy"
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Emissão"
         Columns(1).DataField=   ""
         Columns(1).NumberFormat=   "dd/mm/yy"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Nº Documento"
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Histórico"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Valor"
         Columns(4).DataField=   ""
         Columns(4).NumberFormat=   "Standard"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Pagamento"
         Columns(5).DataField=   ""
         Columns(5).NumberFormat=   "Short Date"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "CodTipoDoc"
         Columns(6).DataField=   ""
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "Tipo Documento"
         Columns(7).DataField=   ""
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "CodPcr"
         Columns(8).DataField=   ""
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "Centro Resultado"
         Columns(9).DataField=   ""
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "CodConta"
         Columns(10).DataField=   ""
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "Conta Contábil"
         Columns(11).DataField=   ""
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   12
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=12"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1376"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1296"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1049105"
         Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
         Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(9)=   "Column(1).Width=1402"
         Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=1323"
         Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=1049105"
         Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(15)=   "Column(1).AllowFocus=0"
         Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(17)=   "Column(1)._MinWidth=80414148"
         Splits(0)._ColumnProps(18)=   "Column(2).Width=1984"
         Splits(0)._ColumnProps(19)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(20)=   "Column(2)._WidthInPix=1905"
         Splits(0)._ColumnProps(21)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(22)=   "Column(2)._ColStyle=1049104"
         Splits(0)._ColumnProps(23)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(24)=   "Column(2).AllowFocus=0"
         Splits(0)._ColumnProps(25)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(26)=   "Column(3).Width=5001"
         Splits(0)._ColumnProps(27)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(28)=   "Column(3)._WidthInPix=4921"
         Splits(0)._ColumnProps(29)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(30)=   "Column(3)._ColStyle=1049104"
         Splits(0)._ColumnProps(31)=   "Column(3).WrapText=1"
         Splits(0)._ColumnProps(32)=   "Column(3).AllowFocus=0"
         Splits(0)._ColumnProps(33)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(34)=   "Column(3)._MinWidth=81618960"
         Splits(0)._ColumnProps(35)=   "Column(4).Width=1746"
         Splits(0)._ColumnProps(36)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(37)=   "Column(4)._WidthInPix=1667"
         Splits(0)._ColumnProps(38)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(39)=   "Column(4)._ColStyle=1049362"
         Splits(0)._ColumnProps(40)=   "Column(4).WrapText=1"
         Splits(0)._ColumnProps(41)=   "Column(4).AllowFocus=0"
         Splits(0)._ColumnProps(42)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(43)=   "Column(5).Width=1640"
         Splits(0)._ColumnProps(44)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(45)=   "Column(5)._WidthInPix=1561"
         Splits(0)._ColumnProps(46)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(47)=   "Column(5)._ColStyle=1049105"
         Splits(0)._ColumnProps(48)=   "Column(5).WrapText=1"
         Splits(0)._ColumnProps(49)=   "Column(5).AllowFocus=0"
         Splits(0)._ColumnProps(50)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(51)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(52)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(53)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(54)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(55)=   "Column(6)._ColStyle=1048848"
         Splits(0)._ColumnProps(56)=   "Column(6).Visible=0"
         Splits(0)._ColumnProps(57)=   "Column(6).WrapText=1"
         Splits(0)._ColumnProps(58)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(59)=   "Column(7).Width=2302"
         Splits(0)._ColumnProps(60)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(61)=   "Column(7)._WidthInPix=2223"
         Splits(0)._ColumnProps(62)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(63)=   "Column(7)._ColStyle=1049104"
         Splits(0)._ColumnProps(64)=   "Column(7).WrapText=1"
         Splits(0)._ColumnProps(65)=   "Column(7).AllowFocus=0"
         Splits(0)._ColumnProps(66)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(67)=   "Column(8).Width=2725"
         Splits(0)._ColumnProps(68)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(69)=   "Column(8)._WidthInPix=2646"
         Splits(0)._ColumnProps(70)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(71)=   "Column(8)._ColStyle=1048848"
         Splits(0)._ColumnProps(72)=   "Column(8).Visible=0"
         Splits(0)._ColumnProps(73)=   "Column(8).WrapText=1"
         Splits(0)._ColumnProps(74)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(75)=   "Column(9).Width=2328"
         Splits(0)._ColumnProps(76)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(77)=   "Column(9)._WidthInPix=2249"
         Splits(0)._ColumnProps(78)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(79)=   "Column(9)._ColStyle=1049104"
         Splits(0)._ColumnProps(80)=   "Column(9).WrapText=1"
         Splits(0)._ColumnProps(81)=   "Column(9).AllowFocus=0"
         Splits(0)._ColumnProps(82)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(83)=   "Column(9)._MinWidth=80457508"
         Splits(0)._ColumnProps(84)=   "Column(10).Width=2725"
         Splits(0)._ColumnProps(85)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(86)=   "Column(10)._WidthInPix=2646"
         Splits(0)._ColumnProps(87)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(88)=   "Column(10)._ColStyle=1048848"
         Splits(0)._ColumnProps(89)=   "Column(10).Visible=0"
         Splits(0)._ColumnProps(90)=   "Column(10).WrapText=1"
         Splits(0)._ColumnProps(91)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(92)=   "Column(10)._MinWidth=64"
         Splits(0)._ColumnProps(93)=   "Column(11).Width=2064"
         Splits(0)._ColumnProps(94)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(95)=   "Column(11)._WidthInPix=1984"
         Splits(0)._ColumnProps(96)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(97)=   "Column(11)._ColStyle=1049104"
         Splits(0)._ColumnProps(98)=   "Column(11).WrapText=1"
         Splits(0)._ColumnProps(99)=   "Column(11).AllowFocus=0"
         Splits(0)._ColumnProps(100)=   "Column(11).Order=12"
         Splits(0)._ColumnProps(101)=   "Column(11)._MinWidth=64"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         AllowUpdate     =   0   'False
         DataMode        =   4
         DefColWidth     =   0
         HeadLines       =   1,5
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   12632256
         RowDividerColor =   12632256
         RowSubDividerColor=   12632256
         DirectionAfterEnter=   1
         MaxRows         =   250000
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=32,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34"
         _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=35"
         _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
         _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
         _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
         _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
         _StyleDefs(16)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
         _StyleDefs(17)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
         _StyleDefs(18)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
         _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
         _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
         _StyleDefs(21)  =   "Splits(0).FooterStyle:id=45,.parent=3"
         _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
         _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
         _StyleDefs(24)  =   "Splits(0).EditorStyle:id=47,.parent=7"
         _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
         _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
         _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=28,.parent=43,.alignment=2,.valignment=2"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=44,.alignment=2"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=45"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=47"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=32,.parent=43,.alignment=2,.valignment=2"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=44,.alignment=2"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=45"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=47"
         _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=58,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=44,.alignment=2"
         _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=45"
         _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=47"
         _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=62,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=59,.parent=44,.alignment=2"
         _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=60,.parent=45"
         _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=61,.parent=47"
         _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=66,.parent=43,.alignment=1,.valignment=2"
         _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=63,.parent=44,.alignment=1"
         _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=64,.parent=45"
         _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=65,.parent=47"
         _StyleDefs(50)  =   "Splits(0).Columns(5).Style:id=70,.parent=43,.alignment=2,.valignment=2"
         _StyleDefs(51)  =   "Splits(0).Columns(5).HeadingStyle:id=67,.parent=44,.alignment=2"
         _StyleDefs(52)  =   "Splits(0).Columns(5).FooterStyle:id=68,.parent=45"
         _StyleDefs(53)  =   "Splits(0).Columns(5).EditorStyle:id=69,.parent=47"
         _StyleDefs(54)  =   "Splits(0).Columns(6).Style:id=16,.parent=43"
         _StyleDefs(55)  =   "Splits(0).Columns(6).HeadingStyle:id=13,.parent=44"
         _StyleDefs(56)  =   "Splits(0).Columns(6).FooterStyle:id=14,.parent=45"
         _StyleDefs(57)  =   "Splits(0).Columns(6).EditorStyle:id=15,.parent=47"
         _StyleDefs(58)  =   "Splits(0).Columns(7).Style:id=74,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(59)  =   "Splits(0).Columns(7).HeadingStyle:id=71,.parent=44,.alignment=2"
         _StyleDefs(60)  =   "Splits(0).Columns(7).FooterStyle:id=72,.parent=45"
         _StyleDefs(61)  =   "Splits(0).Columns(7).EditorStyle:id=73,.parent=47"
         _StyleDefs(62)  =   "Splits(0).Columns(8).Style:id=20,.parent=43"
         _StyleDefs(63)  =   "Splits(0).Columns(8).HeadingStyle:id=17,.parent=44"
         _StyleDefs(64)  =   "Splits(0).Columns(8).FooterStyle:id=18,.parent=45"
         _StyleDefs(65)  =   "Splits(0).Columns(8).EditorStyle:id=19,.parent=47"
         _StyleDefs(66)  =   "Splits(0).Columns(9).Style:id=78,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(67)  =   "Splits(0).Columns(9).HeadingStyle:id=75,.parent=44,.alignment=2"
         _StyleDefs(68)  =   "Splits(0).Columns(9).FooterStyle:id=76,.parent=45"
         _StyleDefs(69)  =   "Splits(0).Columns(9).EditorStyle:id=77,.parent=47"
         _StyleDefs(70)  =   "Splits(0).Columns(10).Style:id=24,.parent=43"
         _StyleDefs(71)  =   "Splits(0).Columns(10).HeadingStyle:id=21,.parent=44"
         _StyleDefs(72)  =   "Splits(0).Columns(10).FooterStyle:id=22,.parent=45"
         _StyleDefs(73)  =   "Splits(0).Columns(10).EditorStyle:id=23,.parent=47"
         _StyleDefs(74)  =   "Splits(0).Columns(11).Style:id=82,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(75)  =   "Splits(0).Columns(11).HeadingStyle:id=79,.parent=44,.alignment=2"
         _StyleDefs(76)  =   "Splits(0).Columns(11).FooterStyle:id=80,.parent=45"
         _StyleDefs(77)  =   "Splits(0).Columns(11).EditorStyle:id=81,.parent=47"
         _StyleDefs(78)  =   "Named:id=33:Normal"
         _StyleDefs(79)  =   ":id=33,.parent=0"
         _StyleDefs(80)  =   "Named:id=34:Heading"
         _StyleDefs(81)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(82)  =   ":id=34,.wraptext=-1"
         _StyleDefs(83)  =   "Named:id=35:Footing"
         _StyleDefs(84)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(85)  =   "Named:id=36:Selected"
         _StyleDefs(86)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(87)  =   "Named:id=37:Caption"
         _StyleDefs(88)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(89)  =   "Named:id=38:HighlightRow"
         _StyleDefs(90)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(91)  =   "Named:id=39:EvenRow"
         _StyleDefs(92)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(93)  =   "Named:id=40:OddRow"
         _StyleDefs(94)  =   ":id=40,.parent=33"
         _StyleDefs(95)  =   "Named:id=41:RecordSelector"
         _StyleDefs(96)  =   ":id=41,.parent=34"
         _StyleDefs(97)  =   "Named:id=42:FilterBar"
         _StyleDefs(98)  =   ":id=42,.parent=33"
      End
      Begin VB.CommandButton CmdRestDevolucao 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Restituição/&Devolução"
         Enabled         =   0   'False
         Height          =   330
         Left            =   3615
         TabIndex        =   5
         Top             =   3645
         Width           =   1815
      End
      Begin VB.CommandButton CmdInsereDespesa 
         Caption         =   "I&nserir"
         Height          =   330
         Left            =   105
         TabIndex        =   2
         Top             =   3645
         Width           =   1080
      End
      Begin VB.CommandButton CmdRemoverDespesa 
         Caption         =   "&Excluir"
         Height          =   330
         Left            =   2445
         TabIndex        =   4
         Top             =   3645
         Width           =   1080
      End
      Begin VB.CommandButton CmdAlteraDespesa 
         Caption         =   "&Alterar"
         Height          =   330
         Left            =   1275
         TabIndex        =   3
         Top             =   3645
         Width           =   1080
      End
      Begin VB.Label LblTotaldespesas 
         BackStyle       =   0  'Transparent
         Caption         =   "Total de Despesas:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400040&
         Height          =   210
         Left            =   5730
         TabIndex        =   59
         Top             =   3690
         Width           =   1725
      End
      Begin VB.Label LblTotPrestContas 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   7425
         TabIndex        =   57
         Top             =   3660
         Width           =   1485
      End
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   105
      Top             =   4965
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
End
Attribute VB_Name = "FrmPrestacaoContas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Xtipomov As String
Dim Xdebcred As String
Dim Xdespesa As String
Dim Fatura As Integer 'gera o novo nº da fatura
Dim RestDev As String
Dim XControle As Integer
Dim XTotRestDev As Double

Dim Vetor1 As New XArray
Dim Vetor2 As New XArray 'Vetor com os dados da rest/devolucao
Dim entrou As Boolean 'Cadastrou uma Restituiçào ou uma Devolução

Sub subInsereRegistro(VetorCampos As Variant, Vetor As XArray, Qtd As Integer)
    Dim Cont As Integer
    Dim x As Integer
    
    'Insere um regitro no vetor
    
    'VetorCampos - vetor simples com os valores a inserir na respectiva ordem do grid
    'Vetor - vetor que será preenchido
    'qtd - qtd. de posições do vetor
    
    If Vetor.UpperBound(1) <> 0 Or Vetor(0, 0) <> Empty Then
        Vetor.Insert 1, Vetor.UpperBound(1) + 1
    End If
    Cont = Vetor.UpperBound(1)
    For x = 0 To Qtd
        subSetaVal Vetor, Cont, x, FunNulo(VetorCampos(x))
    Next
End Sub


Sub subDesabilitaBotoes()
    CmdInsereDespesa.Enabled = False
    CmdAlteraDespesa.Enabled = False
    CmdRemoverDespesa.Enabled = False
End Sub
                                                        
Sub subHabilitaBotoes()
    CmdInsereDespesa.Enabled = True
    CmdAlteraDespesa.Enabled = True
    CmdRemoverDespesa.Enabled = True
End Sub

Function funChecarCampos() As Boolean
    funChecarCampos = True
    If Not (entrou) Then
        If FunObrigatorioTXT(TxtVlDespesa, "O preenchimento do campo Valor é obrigatório.") Then Exit Function
        If FunObrigatorioCBO(CboPcr, "O preenchimento do campo Centro Resultado é obrigatório.") Then Exit Function
        If FunObrigatorioMSK(Mskconta, "O preenchimento do campo Conta Contábil é obrigatório.") Then Exit Function
    Else
        If FunObrigatorioCBOX(CboStatusrestdev, "Status é Obrigatório") Then Exit Function
        If CboStatusrestdev.ListIndex = 1 Then 'Realizado
            If IsNull(DtpPagRestDev.Value) Then
                MsgBox "O preenchimento da Data de Pagamento é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
                Exit Function
            End If
        End If
        If RestDev = "R" Then
            If FunObrigatorioCBOX(CboTipoPagto, "O preenchimento do campo Tipo Pagamento é obrigatório.") Then Exit Function
        Else
            If FunObrigatorioCBOX(CboTipoPagto2, "O preenchimento do campo Tipo Pagamento é obrigatório.") Then Exit Function
        End If
        If FunObrigatorioCBO(CboCCorrente2, "O preenchimento do campo Conta Corrente é obrigatório.") Then Exit Function
        If FunObrigatorioCBO(CboHistoricoRestDev, "Histórico é Obrigatório") Then Exit Function
        If FunObrigatorioCBO(CboPcr2, "O preenchimento do campo Centro Resultado é obrigatório.") Then Exit Function
        If FunObrigatorioMSK(MskConta2, "O preenchimento do campo Conta Contábil é obrigatório.") Then Exit Function
    End If
    
    funChecarCampos = False
End Function

Sub subPrepararInsercao()
    DtpPagto.Value = Format(Now, "dd/mm/yy")
    TxtVlDespesa.Text = ""
    CboPcr.Text = ""
    Mskconta.Text = ""
    CboPlanoContas.Text = ""
    CboHistorico.Text = ""
    CboTipoDoc.Text = ""
    MskNumdocumento.Text = ""
End Sub

Private Sub botao_conf_Click()
    On Error GoTo TrataErro

    'Função para verificar preenchimento dos campos obrigatórios
    If funChecarCampos Then Exit Sub
        
    '***************CONTABILIDADE*******************
    If XGB_PQUALICONT Then 'Se possui o módulo de contabilidade
        If funMesFechado(DtpPagto.Value) <> "A" Then
            MsgBox "Não é possível cadastrar a Nota com essa data de Pagamento, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    '***********************************************
        
    If Xdespesa = "A" Then
       LblTotPrestContas = CDbl(LblTotPrestContas) - CDbl(TxtVlDespesa.Text)
    End If
    
    If Xdespesa = "I" Then
       'subInsereRegistroVetor Array(MskEntrada.Text, MskEmissao.Text, MskNumdocumento.Text, CboHistorico.Text, TxtVlDespesa.Text, MskPagto.Text, CboTipoDoc.BoundText, CboTipoDoc.Text, CboPcr.BoundText, MskConta.Text), Vetor1, TDBGrid1
       subInsereRegistroVetor Array(Format(DtpEntrada.Value, "dd/mm/yyyy"), Format(DtpEmissao.Value, "dd/mm/yyyy"), MskNumdocumento.Text, CboHistorico.Text, TxtVlDespesa.Text, Format(DtpPagto.Value, "dd/mm/yyyy"), CboTipoDoc.BoundText, CboTipoDoc.Text, DatPcr.Recordset.Fields("cere_cd_pcr"), MskPcr.Text, DatConta.Recordset.Fields("plco_cd_conta"), Mskconta.Text), Vetor1, TDBGrid1
    ElseIf Xdespesa = "A" Then
        TDBGrid1.Columns("Entrada").Text = Format(DtpEntrada.Value, "dd/mm/yyyy")
        TDBGrid1.Columns("Emissão").Text = Format(DtpEmissao.Value, "dd/mm/yyyy")
        TDBGrid1.Columns("Pagamento").Text = Format(DtpPagto.Value, "dd/mm/yyyy")
        TDBGrid1.Columns("Histórico").Text = FunNulo(CboHistorico.Text)
        TDBGrid1.Columns("Valor").Text = Format$(TxtVlDespesa.Text, "standard")
        TDBGrid1.Columns("CodPcr").Text = DatPcr.Recordset.Fields("cere_cd_pcr")
        TDBGrid1.Columns("Centro Resultado").Text = CboPcr.BoundText
        TDBGrid1.Columns("CodConta").Text = DatConta.Recordset.Fields("plco_cd_conta")
        TDBGrid1.Columns("Conta Contábil").Text = Mskconta.Text
        TDBGrid1.Columns("CodTipoDoc").Text = CboTipoDoc.BoundText
        TDBGrid1.Columns("Tipo Documento").Text = CboTipoDoc.Text
        TDBGrid1.Columns("Nº Documento").Text = MskNumdocumento.Text
        TDBGrid1.Update
    End If
    DtpEntrada.Enabled = True
    PnlDespesa.Visible = False
    PnlDespesa.Enabled = False
        
    If Vetor1(0, 0) <> Empty Then
        subHabilitaBotoes
        LblTotPrestContas.Caption = (funSomaColuna(Vetor1, 4))
    Else
        CmdInsereDespesa.Enabled = True
    End If
    TDBGrid1.Enabled = True
    CmdRestDevolucao.Enabled = True
    CmdGravar.Enabled = True
    
ResumoDoErro:
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Resume ResumoDoErro
End Sub


Private Sub CboCCorrente2_Change()
    If CboCCorrente2.Text <> "" Then
        DatContaCorrente.Recordset.Bookmark = CboCCorrente2.SelectedItem
    End If
End Sub

Private Sub CboFornecedor_Change()
    Dim codforn As Integer
    Dim xsaldo As Double
    Dim XSaldoForn As Double
    Dim XVlPrestContas As Double
    Dim XDevolucoes As Double
    Dim XRestituicoes As Double
    Dim ResDoc As Object
    Dim Sql As String
    
    codforn = CboFornecedor.BoundText
    
    CmdRestDevolucao.Enabled = False
    PnlPrestContas.Enabled = False
    subDesabilitaBotoes
    
    'Calculando o total da conta de adiantamento
    'subQOpenRecordset ResDoc, "SELECT NotasFiscais.nofi_vl_valor,Notasfiscais.nofi_tx_controle, NotasFiscais.focl_cd_forncli, TipoDocumentos.tido_tx_adiantamento FROM NotasFiscais LEFT JOIN TipoDocumentos ON notasfiscais.tido_cd_tipodoc = tipodocumentos.tido_cd_tipodoc where tipodocumentos.tido_tx_adiantamento = '1' and notasfiscais.nofi_tx_controle <> '' and notasfiscais.focl_cd_forncli = " & codforn, "Estatico"
    SubQOpenRecordset ResDoc, "SELECT NotasFiscais.nofi_vl_valor,Notasfiscais.nofi_tx_status, NotasFiscais.focl_cd_forncli, TipoDocumentos.tido_tx_adiantamento FROM NotasFiscais LEFT JOIN TipoDocumentos ON notasfiscais.tido_cd_tipodoc = tipodocumentos.tido_cd_tipodoc where tipodocumentos.tido_tx_adiantamento = '1' and notasfiscais.nofi_tx_status = 'R' and notasfiscais.empr_cd_empresa= " & PCodEmpresa & " and notasfiscais.focl_cd_forncli = " & codforn, "Estatico"
    If Not ResDoc.BOF And Not ResDoc.BOF Then
        ResDoc.MoveFirst
        While (Not ResDoc.BOF And Not ResDoc.EOF)
            xsaldo = xsaldo + ResDoc!nofi_vl_valor
            ResDoc.MoveNext
        Wend
    End If
    ResDoc.Close
    
    'Calculando o total das prestações de contas
    SubQOpenRecordset ResDoc, "SELECT NotasFiscais.nofi_vl_valor, NotasFiscais.focl_cd_forncli, TipoDocumentos.tido_tx_prestcontas, TipoDocumentos.tido_tx_bancario FROM NotasFiscais LEFT JOIN TipoDocumentos ON notasfiscais.tido_cd_tipodoc = tipodocumentos.tido_cd_tipodoc where tipodocumentos.tido_tx_prestcontas = '1' and TipoDocumentos.tido_tx_bancario = '0' and notasfiscais.empr_cd_empresa= " & PCodEmpresa & " and notasfiscais.focl_cd_forncli = " & codforn, "Estatico"
    If Not ResDoc.BOF And Not ResDoc.BOF Then
        ResDoc.MoveFirst
        While (Not ResDoc.BOF And Not ResDoc.EOF)
            XVlPrestContas = XVlPrestContas + ResDoc!nofi_vl_valor
            ResDoc.MoveNext
        Wend
    End If
    ResDoc.Close
    
    'Calculando as Devoluções e/ou restituições
    SubQOpenRecordset ResDoc, "SELECT NotasFiscais.nofi_tx_tipomov,NotasFiscais.nofi_vl_valor, NotasFiscais.focl_cd_forncli, TipoDocumentos.tido_tx_prestcontas , TipoDocumentos.tido_tx_bancario FROM NotasFiscais LEFT JOIN TipoDocumentos ON notasfiscais.tido_cd_tipodoc = tipodocumentos.tido_cd_tipodoc where tipodocumentos.tido_tx_prestcontas = '1' and TipoDocumentos.tido_tx_bancario = '1' and notasfiscais.empr_cd_empresa= " & PCodEmpresa & " and notasfiscais.focl_cd_forncli = " & codforn, "Estatico"
    If Not ResDoc.BOF And Not ResDoc.BOF Then
        ResDoc.MoveFirst
        While (Not ResDoc.BOF And Not ResDoc.EOF)
            If ResDoc!nofi_tx_tipomov = "E" Then
                XDevolucoes = XDevolucoes + ResDoc!nofi_vl_valor
            ElseIf ResDoc!nofi_tx_tipomov = "S" Then
                XRestituicoes = XRestituicoes + ResDoc!nofi_vl_valor
            End If
            ResDoc.MoveNext
        Wend
    End If
    ResDoc.Close
    XSaldoForn = xsaldo - (XVlPrestContas + XDevolucoes - XRestituicoes)
    XSaldoForn = -XSaldoForn
    PnlPrestContas.Enabled = True
    CmdInsereDespesa.Enabled = True
    CmdAlteraDespesa.Enabled = False
    CmdRemoverDespesa.Enabled = False
    LblValorTotal.Caption = Format$(XSaldoForn, "standard")
    If LblValorTotal.Caption <> 0 Then
        CmdRestDevolucao.Enabled = True
    End If
    
    Sql = "SELECT * from ConsFINPrestContas WHERE tido_tx_prestcontas = '1' and empr_cd_empresa = " & PCodEmpresa & " and focl_cd_forncli = " & CboFornecedor.BoundText & " and nofi_tx_controle = ''"
    subCarregaVetor Sql, Array("nofi_dt_entrada", "nofi_dt_emissao", "nofi_nr_documento", "nofi_tx_historico", "dupl_vl_valor", "dupl_dt_pagrec", "tido_cd_tipodoc", "cere_cd_pcr", "cere_cd_estruturado", "plco_cd_conta", "plco_cd_codreduzido"), Vetor1, TDBGrid1
    subConectarControleDadosNV DatTipoDoc, "SELECT * FROM Tipodocumentos where tido_tx_prestcontas = '1' and tido_tx_bancario = '0' ORDER BY tido_tx_descricao", Estatico
    subConectarControleDadosNV DatHistorico, "SELECT * FROM Historicos WHERE hist_tx_Tipo = 'D' ORDER BY hist_tx_descricao", Estatico
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
    'subConectarControleDados DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') ORDER BY plco_cd_estruturado", Estatico
    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') ORDER BY plco_tx_desccontabil", Estatico
End Sub

Private Sub CboFornecedor_DblClick(Area As Integer)
    FrmFatura.MousePointer = vbHourglass
    FrmFornecedores.Show 1
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub CboPcr_Change()
    If CboPcr.Text <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPcr.BoundText = MskPcr.Text
            CboPcr.SetFocus
            Exit Sub
        End If
        MskPcr.Text = CboPcr.BoundText
    End If
End Sub

Private Sub CboPcr2_Change()
    If CboPcr2.Text <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr2.SelectedItem
        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPcr2.BoundText = MskPcr2.Text
            CboPcr2.SetFocus
            Exit Sub
        End If
        MskPcr2.Text = CboPcr2.BoundText
    End If
End Sub

Private Sub CboPlanoContas_Change()
    If CboPlanoContas.Text <> "" Then
        DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
        If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPlanoContas.BoundText = MskConta2.Text
            CboPlanoContas.SetFocus
            Exit Sub
        End If
        Mskconta.Text = CboPlanoContas.BoundText
    End If
End Sub

Private Sub CboPlanoContas2_Change()
    If CboPlanoContas2.Text <> "" Then
        DatConta2.Recordset.Bookmark = CboPlanoContas2.SelectedItem
        If DatConta2.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPlanoContas2.BoundText = MskConta2.Text
            CboPlanoContas2.SetFocus
            Exit Sub
        End If
        MskConta2.Text = CboPlanoContas2.BoundText
    End If
End Sub

Private Sub CboStatusrestdev_Click()
    If CboStatusrestdev.ListIndex = 1 Then
        TxtDocPagto.Enabled = True
        DtpPagRestDev.Enabled = True
    Else
        TxtDocPagto.Text = ""
        TxtDocPagto.Enabled = False
        DtpPagRestDev.Value = Null
        DtpPagRestDev.Enabled = False
    End If
End Sub


Private Sub CmdAlteraDespesa_Click()
    subDesabilitaBotoes
    TDBGrid1.Enabled = False
    
    Xdespesa = "A"
    PnlDespesa.Visible = True
    PnlDespesa.Enabled = True
    PnlDespesa.Left = 120
    PnlDespesa.Top = 120
    PnlDespesa.Caption = "Alteração de Despesas"
    
    TxtVlDespesa.Text = Format$(TDBGrid1.Columns("Valor"), "standard")
    DtpEntrada.Value = Format$(TDBGrid1.Columns("Entrada").Text, "DD/MM/YY")
    DtpEmissao.Value = Format$(TDBGrid1.Columns("Emissão").Text, "DD/MM/YY")
    DtpPagto.Value = Format$(TDBGrid1.Columns("Pagamento").Text, "DD/MM/YY")
    CboTipoDoc.BoundText = TDBGrid1.Columns("CodTipoDoc").Text
    MskNumdocumento.Text = TDBGrid1.Columns("Nº Documento").Text
    CboPcr.BoundText = TDBGrid1.Columns("Centro Resultado").Text
    Mskconta.Text = TDBGrid1.Columns("Conta Contábil").Text
    CboHistorico.Text = TDBGrid1.Columns("Histórico").Text
   
End Sub

Private Sub CmdDesistir_Click()
    Unload Me
End Sub

Private Sub CmdGravar_Click()
    Dim Sql As String
    Dim XNumDoc As String
    Dim ResFormulario As Object
    Dim ResTipoDoc As Object
    Dim XCodDoc As Integer
    Dim XLT_DOCPAGREC As String

    On Error GoTo TrataErro
          
    If Not entrou Then
        If LblValorTotal.Caption < XTotRestDev + LblTotPrestContas.Caption Then
            MsgBox "Existe Valor a Restituir!", vbCritical, "ATENÇÃO"
        ElseIf LblValorTotal.Caption > XTotRestDev + LblTotPrestContas.Caption Then
            MsgBox "Existe Valor a Devolver!", vbCritical, "ATENÇÃO"
        End If
    End If
              
'******************* Grava dados das despesa **********************
    If Vetor1(0, 0) <> Empty Then
         SubQOpenRecordset ResFormulario, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
             
         TDBGrid1.MoveFirst
         Do While Not TDBGrid1.EOF
             ResFormulario.AddNew
             
             Fatura = FunPegaGuardaUltimo("F")
             If TDBGrid1.Columns("Nº Documento").Text = "" Then
                 XNumDoc = Format(FunPegaGuardaUltimo("D"), "A000000000")
             Else
                 XNumDoc = TDBGrid1.Columns("Nº Documento")
             End If
             XControle = FunPegaGuardaUltimo("C")
             
             ResFormulario!nofi_dt_entrada = Format$(TDBGrid1.Columns("Entrada").Text, "DD/MM/YY")
             ResFormulario!nofi_dt_emissao = Format$(TDBGrid1.Columns("Emissão").Text, "DD/MM/YY")
             ResFormulario!nofi_tx_historico = FunNulo(TDBGrid1.Columns("Histórico").Text)
             ResFormulario!nofi_vl_valor = FunNuloVal(TDBGrid1.Columns("Valor").Text)
             ResFormulario!tido_cd_tipodoc = TDBGrid1.Columns("CodTipoDoc").Text
             ResFormulario!nofi_nr_fatura = Fatura
             ResFormulario!nofi_tx_controle = XControle
             ResFormulario!nofi_tx_tipomov = "S"
             ResFormulario!nofi_tx_status = "R"
             ResFormulario!nofi_nr_documento = XNumDoc
             ResFormulario!focl_cd_forncli = CboFornecedor.BoundText
             ResFormulario!nofi_tx_serie = "U"
             ResFormulario!nofi_tx_distribuir = "N"
             ResFormulario!nofi_tx_tipofatura = "1"
             ResFormulario!empr_cd_empresa = PCodEmpresa
             
             ResFormulario.Update
             
             Chave = ResFormulario!nofi_cd_notafiscal
             
             'Grava Distribuição
             Sql = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
             " VALUES ('" & TDBGrid1.Columns("CodPcr").Text & "','" & TDBGrid1.Columns("CodConta").Text & "'," & FunNuloVal(FunTrataFloat(TDBGrid1.Columns("Valor").Text)) & "," & Chave & ")"
             Conexao.Execute Sql
             
             'Grava Duplicata
             Sql = "INSERT INTO Duplicatas(dupl_nr_duplicata,dupl_dt_vencimento,dupl_vl_valor,dupl_tx_status,dupl_tx_tipopagrec,dupl_tx_debcred,dupl_tx_DocPagRec,dupl_nr_fatura,dupl_dt_pagrec)" & _
                   " VALUES ('U'," & FunNuloData(TDBGrid1.Columns("Pagamento").Text, NomeSgbd) & "," & FunNuloVal(FunTrataFloat(TDBGrid1.Columns("Valor").Text)) & ",'R','6','D','" & Format(CStr(FunPegaGuardaUltimo("PR")), "A00000") & "'," & Fatura & "," & FunNuloData(TDBGrid1.Columns("Pagamento").Text, NomeSgbd) & ")"
             Conexao.Execute Sql
             
             '***************CONTABILIDADE*******************
             'contabiliza sempre porque já nasce realizado
             'A variável ResTipoDoc foi reutilizada para abrir a tabela de duplicatas para obter seu código
             SubQOpenRecordset ResTipoDoc, "SELECT dupl_cd_Duplicata FROM Duplicatas WHERE dupl_nr_Fatura = " & Fatura & "", Estatico
             'SubBaseCaixa ResTipoDoc!dupl_cd_Duplicata, DtpPagto.Value, False
             SubContabilizarParcela ResTipoDoc!dupl_cd_duplicata, DtpPagto.Value, False
             ResTipoDoc.Close
             '***********************************************
             TDBGrid1.MoveNext
         Loop
                                 
         ResFormulario.Close
    End If
                  
'************** Gravar os dados da Restituição/Devolução *******
    If entrou = True Then
        If Vetor2(0, 0) <> Empty Then
            'Obter o código do tipo do documento
            If RestDev = "R" Then 'Restituição
                SubQOpenRecordset ResTipoDoc, "SELECT tido_cd_tipodoc FROM TipoDocumentos WHERE tido_tx_sigla= 'REST'", Estatico
                Xtipomov = "S"
                Xdebcred = "D"
            ElseIf RestDev = "D" Then 'Devolução
                SubQOpenRecordset ResTipoDoc, "SELECT tido_cd_tipodoc FROM TipoDocumentos WHERE tido_tx_sigla= 'DEV'", Estatico
                Xtipomov = "E"
                Xdebcred = "C"
            End If
            XCodDoc = ResTipoDoc!tido_cd_tipodoc
            ResTipoDoc.Close
            
            SubQOpenRecordset ResFormulario, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
            ResFormulario.AddNew
            
            Fatura = FunPegaGuardaUltimo("F")
            XNumDoc = Format(FunPegaGuardaUltimo("D"), "A000000000")
            XControle = FunPegaGuardaUltimo("C")
            
            ResFormulario!nofi_vl_valor = FunNuloVal(Vetor2(0, 0))
            ResFormulario!nofi_dt_entrada = Format$(Vetor2(0, 1), "DD/MM/YY")
            ResFormulario!nofi_dt_emissao = Format$(Vetor2(0, 1), "DD/MM/YY")
            ResFormulario!nofi_tx_status = Vetor2(0, 2)
            ResFormulario!nofi_tx_historico = FunNulo(Vetor2(0, 6))
            ResFormulario!nofi_nr_fatura = Fatura
            ResFormulario!nofi_tx_controle = XControle
            ResFormulario!nofi_tx_tipomov = Xtipomov
            ResFormulario!nofi_nr_documento = XNumDoc
            ResFormulario!focl_cd_forncli = CboFornecedor.BoundText
            ResFormulario!nofi_tx_serie = "U"
            ResFormulario!nofi_tx_distribuir = "N"
            ResFormulario!nofi_tx_tipofatura = "1"
            ResFormulario!empr_cd_empresa = PCodEmpresa
            If RestDev = "R" Then 'Restituição
                ResFormulario!tido_cd_tipodoc = XCodDoc
            ElseIf RestDev = "D" Then 'Devolução
                ResFormulario!tido_cd_tipodoc = XCodDoc
            End If
            ResFormulario.Update
            
            Chave = ResFormulario!nofi_cd_notafiscal
            
            ResFormulario.Close
            
            'Grava Distribuição
            Sql = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
            " VALUES ('" & Vetor2(0, 7) & "','" & Vetor2(0, 9) & "'," & FunNuloVal(FunTrataFloat(Vetor2(0, 0))) & "," & Chave & ")"
            Conexao.Execute Sql
            
            'Grava Duplicata
            If Vetor2(0, 4) <> Empty Then
                XLT_DOCPAGREC = Vetor2(0, 4)
            Else
                XLT_DOCPAGREC = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
            End If
            
            Sql = "INSERT INTO Duplicatas(dupl_nr_duplicata,dupl_vl_valor,dupl_dt_vencimento,dupl_tx_status,dupl_tx_tipopagrec,dupl_tx_docpagrec,coco_cd_codigo,dupl_tx_debcred,dupl_nr_fatura,dupl_dt_pagrec)" & _
                  " VALUES ('U'," & FunNuloVal(FunTrataFloat(Vetor2(0, 0))) & ", " & FunNuloData(Vetor2(0, 1), NomeSgbd) & ",'" & Vetor2(0, 2) & "','" & Vetor2(0, 3) & "','" & XLT_DOCPAGREC & "','" & Vetor2(0, 5) & "','" & Xdebcred & "'," & Fatura & "," & FunNuloData(Vetor2(0, 11), NomeSgbd) & ")"
            Conexao.Execute Sql
        End If
        '***************CONTABILIDADE*******************
        If CboStatusrestdev.Text = "Realizado" Then 'contabiliza só se for realizado, pois não existe provisão para TB
            SubQOpenRecordset ResFormulario, "SELECT dupl_cd_Duplicata FROM Duplicatas WHERE dupl_nr_Fatura = " & Fatura & "", Estatico
            'SubBaseCaixa ResFormulario!dupl_cd_Duplicata, DtpPagRestDev.Value, False
            SubContabilizarParcela ResFormulario!dupl_cd_duplicata, DtpPagRestDev.Value, False
            ResFormulario.Close
        End If
        '***********************************************
    End If
          
    Unload Me
    Exit Sub
      
TrataErro:
    funTrataErros (ComMensagem)
End Sub



Private Sub CmdInsereDespesa_Click()
    FrmPrestacaoContas.MousePointer = vbHourglass
    Chave = -1
    ChaveDp = -1
    subPrepararInsercao
    Xdespesa = "I"
    PnlDespesa.Visible = True
    PnlDespesa.Enabled = True
    PnlDespesa.Left = 120
    PnlDespesa.Top = 465
    DtpEntrada.Value = Format$(Now, "DD/MM/YY")
    DtpEmissao.Value = Format$(Now, "DD/MM/YY")
    DtpPagto.Value = Format$(Now, "DD/MM/YY")
    MskPcr.Mask = ""
    MskPcr.Text = ""
    MskPcr.Mask = pPCRmascara
    TxtVlDespesa.SetFocus
    CmdAlteraDespesa.Enabled = True
    CmdRemoverDespesa.Enabled = True
    FrmPrestacaoContas.MousePointer = vbDefault
End Sub

Private Sub CmdLimparHistorico_Click()
    CboHistorico.BoundText = 0
    CboHistorico.Text = ""
End Sub

Private Sub CmdRemoverDespesa_Click()
   Dim Houve_Erro As Integer

   Houve_Erro = False
    
   subDesabilitaBotoes
   
   TDBGrid1.Enabled = False
   
   If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
        subRemoveRegistroVetor Vetor1, TDBGrid1
   End If
   
   If Vetor1(0, 0) <> Empty Then
       subHabilitaBotoes
       LblTotPrestContas.Caption = (funSomaColuna(Vetor1, 4))
   Else
       CmdInsereDespesa.Enabled = True
       LblTotPrestContas.Caption = ""
   End If
   
   TDBGrid1.Enabled = True
    
   Exit Sub
RotuloErro:
    Houve_Erro = True
    funTrataErros (ComMensagem)
    Resume Next

End Sub

Private Sub CmdConfRestDev_Click()
    Dim XStatus As String
    Dim x As Integer, TipoPag As Integer
    
    On Error GoTo TrataErro
    
    Vetor2.ReDim 0, 0, 0, 11
    
    If Vetor2(0, 0) <> Empty Then
        For x = 0 To 10
            Vetor2(0, x) = Empty
        Next
    End If

    entrou = True
    
    'Função para verificar preenchimento dos campos obrigatórios
    If funChecarCampos Then Exit Sub
    
    If RestDev = "D" Then
       Xdebcred = "C"
       TipoPag = CboTipoPagto2.ItemData(CboTipoPagto2.ListIndex)
    ElseIf RestDev = "R" Then
       Xdebcred = "D"
       TipoPag = CboTipoPagto.ItemData(CboTipoPagto.ListIndex)
    End If
    
    If CboStatusrestdev.ListIndex = 0 Then 'Compromissado
        XStatus = "C"
    ElseIf CboStatusrestdev.ListIndex = 1 Then 'Realizado
        XStatus = "R"
        '***************CONTABILIDADE*******************
        If XGB_PQUALICONT Then 'Se possui o módulo de contabilidade
            If funMesFechado(DtpPagRestDev.Value) <> "A" Then
                If RestDev = "D" Then 'Devolução
                    MsgBox "Não é possível cadastrar a Devolução com essa data de Recebimento, pois o mês contábil já foi fechado. " _
                        + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
                ElseIf RestDev = "R" Then
                    MsgBox "Não é possível cadastrar a Restituição com essa data de Pagamento, pois o mês contábil já foi fechado. " _
                        + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
                End If
                Exit Sub
            End If
        End If
        '***********************************************
    End If
            
    'subInsereRegistro Array(TxtVlRestDev.Text, MskPagRestDev.Text, XStatus, CboTipoPagto.ItemData(CboTipoPagto.ListIndex), TxtDocPagto.Text, CboCCorrente2.BoundText, CboHistoricoRestDev.Text, CboPcr2.BoundText, MskConta2.Text), Vetor2, 8
    subInsereRegistro Array(TxtVlRestDev.Text, Format(DtpVencRestDev.Value, "dd/mm/yyyy"), XStatus, TipoPag, TxtDocPagto.Text, CboCCorrente2.BoundText, CboHistoricoRestDev.Text, DatPcr.Recordset.Fields("cere_cd_pcr"), MskPcr2.Text, DatConta.Recordset.Fields("plco_cd_conta"), MskConta2.Text, Format(DtpPagRestDev.Value, "dd/mm/yyyy")), Vetor2, 11
    XTotRestDev = CDbl(TxtVlRestDev.Text)

    PnlRestDevolucao.Visible = False
    PnlRestDevolucao.Enabled = False
        
    CmdInsereDespesa.Enabled = False
    CmdRestDevolucao.Enabled = False
    'CmdGravar.Enabled = True
    CmdGravar_Click

ResumoDoErro:
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Resume ResumoDoErro
End Sub

Private Sub CmdRestDevolucao_Click()
    Dim Valor As Double
    Dim TotalDespesas As Double
    
    subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
        
    'subDesabilitaBotoes
    
    If LblTotPrestContas.Caption <> "" Then
        TotalDespesas = CDbl(LblTotPrestContas.Caption)
    End If
    If (LblValorTotal.Caption >= 0) Then
        Valor = CDbl(LblValorTotal.Caption) + TotalDespesas
        RestDev = "R"
    ElseIf (LblValorTotal.Caption < 0) Then
        Valor = CDbl(LblValorTotal.Caption) - (-TotalDespesas)
        If Valor > 0 Then
           RestDev = "R"
           CboStatusrestdev.ListIndex = 0
           CboStatusrestdev.Enabled = True
           PnlRestDevolucao.Caption = "Restituição"
        ElseIf Valor < 0 Then
           Valor = -Valor
           PnlRestDevolucao.Caption = "Devolução"
           RestDev = "D"
           CboStatusrestdev.ListIndex = 1
           CboStatusrestdev.Enabled = False
        Else
            MsgBox "Não existe valor a Restituir ou a Devolver.", vbCritical, "ATENÇÃO"
            subHabilitaBotoes
            Exit Sub
        End If
    End If
    
    If RestDev = "R" Then 'Restituição
        'subConectarControleDados DatConta2, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') ORDER BY plco_cd_estruturado", Estatico
        subConectarControleDadosNV DatConta2, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') ORDER BY plco_tx_desccontabil", Estatico
        subConectarControleDadosNV DatHistorico2, "SELECT * FROM Historicos WHERE hist_tx_Tipo = 'D' ORDER BY hist_tx_descricao", Estatico
        CboTipoPagto2.Visible = False
        CboTipoPagto.Visible = True
        LblPagtoRestDev.Caption = "Pagamento:"
        LblTipoPagamento.Caption = "Tipo Pagamento:"
        LblDocPagRec.Caption = "Doc. Pagamento:"
    Else
        'subConectarControleDados DatConta2, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and (plco_tx_recdesp= 'R' or plco_tx_recdesp= 'G') ORDER BY plco_cd_estruturado", Estatico
        subConectarControleDadosNV DatConta2, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo='A' and (plco_tx_recdesp= 'R' or plco_tx_recdesp= 'G') ORDER BY plco_tx_desccontabil", Estatico
        subConectarControleDadosNV DatHistorico2, "SELECT * FROM Historicos WHERE hist_tx_Tipo = 'R' ORDER BY hist_tx_descricao", Estatico
        CboTipoPagto.Visible = False
        CboTipoPagto2.Visible = True
        LblPagtoRestDev.Caption = "Recebimento:"
        LblTipoPagamento.Caption = "Tipo Recebimento:"
        LblDocPagRec.Caption = "Doc. Recebimento:"
    End If
    
    PnlRestDevolucao.Visible = True
    PnlRestDevolucao.Enabled = True
    PnlRestDevolucao.Left = 120
    PnlRestDevolucao.Top = 465
    TxtVlRestDev.Text = Format$(Valor, "standard")
    TxtVlRestDev.SetFocus
    DtpPagRestDev.Value = Format$(Now, "DD/MM/YY")
    DtpVencRestDev.Value = Format$(Now, "DD/MM/YY")
    TxtDocPagto.Text = ""
    CboCCorrente2.Text = ""
    MskPcr2.Mask = ""
    MskPcr2.Text = ""
    MskPcr2.Mask = pPCRmascara
    If RestDev = "R" Then
        CboHistoricoRestDev.Text = "Restituição de Adiantamento: " + "" & CboFornecedor.Text & ""
    Else
        CboHistoricoRestDev.Text = "Devolução de Adiantamento: " + "" & CboFornecedor.Text & ""
    End If
    If CboStatusrestdev.Enabled = True Then CboStatusrestdev.SetFocus
       
End Sub

Private Sub CmdSairDespesas_Click()
    PnlDespesa.Visible = False
    PnlDespesa.Enabled = False
    
    TDBGrid1.Enabled = True
    
    TDBGrid1.MoveFirst
    If (TDBGrid1.ApproxCount) <> 0 Then
        CmdInsereDespesa.Enabled = True
        CmdAlteraDespesa.Enabled = True
        CmdRemoverDespesa.Enabled = True
    Else
        CmdInsereDespesa.Enabled = True
    End If
End Sub

Private Sub CmdSairRestDev_Click()
    PnlRestDevolucao.Visible = False
    PnlRestDevolucao.Enabled = False
    'subHabilitaBotoes
End Sub



Private Sub Form_Load()
    
    On Error GoTo TrataErro
    
    subManutencaoJanelasAtivas "I", "FrmPrestacaoContas"
    
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_fantasia ", Estatico
        
    Set Formulario = FrmPrestacaoContas
                        
    Xdespesa = "I"
    entrou = False
    CboTipoPagto.RemoveItem (1)
    CboTipoPagto.RemoveItem (1)
    CboTipoPagto.RemoveItem (1)
    CboTipoPagto.RemoveItem (2)
    CboTipoPagto2.RemoveItem (1)
    CboTipoPagto2.RemoveItem (1)
    CboTipoPagto2.RemoveItem (1)
    CboTipoPagto2.RemoveItem (1)
Exit Sub

ResumoDoErro:
    Exit Sub

TrataErro:
    If Err.Number = NumberTravaRegistro And Err.Description = DescriptionTravaRegistro Then
        If MsgBox("O exemplo está sendo alterado por outro usuário. Deseja tentar novamente?", vbCritical + vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
            Resume
        Else
            Unload Me
            Exit Sub
        End If
    ElseIf Err.Number = NumberRegistroExcluido And Err.Description = DescriptionRegistroExcluido Then
        MsgBox "O exemplo foi excluído por outro usuário!", vbCritical, "ATENÇÃO"
        Unload Me
        Exit Sub
    Else
        funTrataErros (ComMensagem)
        Resume ResumoDoErro
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "FrmPrestacaoContas"
End Sub

Private Sub MskConta_GotFocus()
    Call subSelecionaMSK(Mskconta)
End Sub

Private Sub MskConta_LostFocus()
    If Mskconta.Text <> "" Then
        CboPlanoContas.BoundText = Mskconta.Text
        If CboPlanoContas.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            Mskconta.SetFocus
        End If
    End If
End Sub

Private Sub MskConta2_GotFocus()
    Call subSelecionaMSK(MskConta2)
End Sub

Private Sub MskConta2_LostFocus()
    If MskConta2.Text <> "" Then
        CboPlanoContas2.BoundText = MskConta2.Text
        If CboPlanoContas2.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskConta2.SetFocus
        End If
    End If
End Sub

Private Sub dtpEntrada_LostFocus()
    If DateDiff("d", DtpEntrada.Value, Now) < 0 Then
       MsgBox "A data de entrada é posterior a data atual!", vbCritical, "ATENÇÃO"
       DtpEntrada.SetFocus
       Exit Sub
    End If
    'DtpEntrada.Enabled = False
End Sub

Private Sub dtpPagto_LostFocus()
    If Not IsNull(DtpPagto.Value) Then
        If DateDiff("d", DtpPagto.Value, DtpEntrada.Value) < 0 Then
            MsgBox "A data de Pagamento é posterior a data de entrada !", vbCritical, "ATENÇÃO"
            DtpPagto.SetFocus
            Exit Sub
        End If
    End If
End Sub

Private Sub MskPcr_GotFocus()
    Call subSelecionaMSK(MskPcr)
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


Private Sub MskPcr2_GotFocus()
    Call subSelecionaMSK(MskPcr2)
End Sub


Private Sub MskPcr2_LostFocus()
    MskPcr2.PromptInclude = False
    If MskPcr2.Text <> "" Then
        MskPcr2.Mask = pPCRmascara
        MskPcr2.PromptInclude = True
        CboPcr2.BoundText = MskPcr2.Text
        If CboPcr2.Text = "" Then
            MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            If MskPcr2.Visible = True Then MskPcr2.SetFocus
        End If
    End If
    MskPcr2.PromptInclude = True
End Sub

Private Sub TxtVlDespesa_LostFocus()
    If IsNumeric(TxtVlDespesa.Text) Then
        TxtVlDespesa.Text = Format$(TxtVlDespesa.Text, "##,##0.00")
    Else
        TxtVlDespesa.Text = ""
    End If
End Sub
