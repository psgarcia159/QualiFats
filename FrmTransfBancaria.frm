VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmTransfBancaria 
   Caption         =   "Transferência Bancária"
   ClientHeight    =   5385
   ClientLeft      =   60
   ClientTop       =   1365
   ClientWidth     =   9435
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   5385
   ScaleWidth      =   9435
   Begin VB.CheckBox ChkComplemento 
      Caption         =   "Com Complemento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   255
      Left            =   120
      TabIndex        =   18
      Top             =   5040
      Width           =   2070
   End
   Begin TabDlg.SSTab TabTransfBancaria 
      Height          =   4860
      Left            =   105
      TabIndex        =   34
      Top             =   45
      Width           =   9270
      _ExtentX        =   16351
      _ExtentY        =   8573
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   529
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "&Transferência"
      TabPicture(0)   =   "FrmTransfBancaria.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FraGeral"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "&Complemento"
      TabPicture(1)   =   "FrmTransfBancaria.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FraComplemento"
      Tab(1).Control(1)=   "Frame2"
      Tab(1).ControlCount=   2
      Begin VB.Frame Frame2 
         Height          =   690
         Left            =   -74835
         TabIndex        =   19
         Top             =   570
         Width           =   2355
         Begin VB.OptionButton OptCred 
            Caption         =   "Crédito"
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
            Left            =   165
            TabIndex        =   20
            Top             =   240
            Value           =   -1  'True
            Width           =   960
         End
         Begin VB.OptionButton OptDeb 
            Caption         =   "Débito"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1260
            TabIndex        =   21
            Top             =   255
            Width           =   960
         End
      End
      Begin VB.Frame FraGeral 
         Height          =   4245
         Left            =   150
         TabIndex        =   0
         Top             =   420
         Width           =   8985
         Begin Threed.SSFrame FraBcOrigem 
            Height          =   1380
            Left            =   165
            TabIndex        =   49
            Top             =   975
            Width           =   8670
            _Version        =   65536
            _ExtentX        =   15293
            _ExtentY        =   2434
            _StockProps     =   14
            Caption         =   "Banco Origem"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ShadowStyle     =   1
            Begin MSDataListLib.DataCombo CboCCorrente1 
               Bindings        =   "FrmTransfBancaria.frx":0038
               Height          =   330
               Left            =   1680
               TabIndex        =   6
               Top             =   210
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
            Begin MSMask.MaskEdBox MskConta 
               Height          =   330
               Left            =   1680
               TabIndex        =   9
               Top             =   930
               Width           =   855
               _ExtentX        =   1508
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   7
               PromptChar      =   "_"
            End
            Begin MSDataListLib.DataCombo CboPlanoContas 
               Bindings        =   "FrmTransfBancaria.frx":0057
               Height          =   330
               Left            =   2610
               TabIndex        =   10
               Top             =   930
               Width           =   5955
               _ExtentX        =   10504
               _ExtentY        =   582
               _Version        =   393216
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
            Begin MSMask.MaskEdBox MskPcr 
               Height          =   330
               Left            =   1680
               TabIndex        =   7
               Top             =   570
               Width           =   855
               _ExtentX        =   1508
               _ExtentY        =   582
               _Version        =   393216
               MaxLength       =   20
               PromptChar      =   " "
            End
            Begin MSDataListLib.DataCombo CboPcr 
               Bindings        =   "FrmTransfBancaria.frx":006E
               Height          =   330
               Left            =   2610
               TabIndex        =   8
               Top             =   570
               Width           =   5955
               _ExtentX        =   10504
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
            Begin VB.Label Label9 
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
               Height          =   210
               Left            =   75
               TabIndex        =   52
               Top             =   615
               Width           =   1560
            End
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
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
               Height          =   210
               Left            =   150
               TabIndex        =   51
               Top             =   975
               Width           =   1485
            End
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               Caption         =   "Banco:"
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
               Left            =   300
               TabIndex        =   50
               Top             =   255
               Width           =   1335
            End
         End
         Begin VB.ComboBox CboStatus 
            Height          =   315
            ItemData        =   "FrmTransfBancaria.frx":0083
            Left            =   4260
            List            =   "FrmTransfBancaria.frx":008D
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   240
            Width           =   2385
         End
         Begin VB.TextBox TxtVlTransf 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   7425
            MaxLength       =   50
            TabIndex        =   3
            Top             =   240
            Width           =   1395
         End
         Begin VB.ComboBox CboTipoPag 
            Height          =   315
            ItemData        =   "FrmTransfBancaria.frx":00AB
            Left            =   2055
            List            =   "FrmTransfBancaria.frx":00C4
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   630
            Width           =   2955
         End
         Begin VB.TextBox TxtDocPagto 
            Enabled         =   0   'False
            Height          =   315
            Left            =   7425
            MaxLength       =   7
            TabIndex        =   5
            Top             =   630
            Width           =   1395
         End
         Begin MSAdodcLib.Adodc DatHistorico 
            Height          =   330
            Left            =   2880
            Top             =   3855
            Visible         =   0   'False
            Width           =   2340
            _ExtentX        =   4128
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
         Begin MSDataListLib.DataCombo CboHistorico 
            Bindings        =   "FrmTransfBancaria.frx":011E
            Height          =   315
            Left            =   1845
            TabIndex        =   16
            Top             =   3840
            Width           =   6585
            _ExtentX        =   11615
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            ListField       =   "hist_tx_descricao"
            BoundColumn     =   "hist_cd_historico"
            Text            =   ""
         End
         Begin Threed.SSCommand CmdLimparHistorico 
            Height          =   330
            Left            =   8460
            TabIndex        =   17
            Top             =   3825
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            Enabled         =   0   'False
            MouseIcon       =   "FrmTransfBancaria.frx":0139
            Picture         =   "FrmTransfBancaria.frx":058B
         End
         Begin Threed.SSFrame FraBcDestino 
            Height          =   1395
            Left            =   165
            TabIndex        =   53
            Top             =   2385
            Width           =   8670
            _Version        =   65536
            _ExtentX        =   15293
            _ExtentY        =   2461
            _StockProps     =   14
            Caption         =   "Banco Destino"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ShadowStyle     =   1
            Begin MSMask.MaskEdBox MskConta3 
               Height          =   330
               Left            =   1680
               TabIndex        =   14
               Top             =   930
               Width           =   855
               _ExtentX        =   1508
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   7
               PromptChar      =   "_"
            End
            Begin MSDataListLib.DataCombo CboPlanoContas3 
               Bindings        =   "FrmTransfBancaria.frx":069D
               Height          =   330
               Left            =   2610
               TabIndex        =   15
               Top             =   930
               Width           =   5955
               _ExtentX        =   10504
               _ExtentY        =   582
               _Version        =   393216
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
            Begin MSMask.MaskEdBox MskPcr3 
               Height          =   330
               Left            =   1680
               TabIndex        =   12
               Top             =   570
               Width           =   855
               _ExtentX        =   1508
               _ExtentY        =   582
               _Version        =   393216
               MaxLength       =   20
               PromptChar      =   " "
            End
            Begin MSDataListLib.DataCombo CboPcr3 
               Bindings        =   "FrmTransfBancaria.frx":06B4
               Height          =   330
               Left            =   2610
               TabIndex        =   13
               Top             =   570
               Width           =   5955
               _ExtentX        =   10504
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
            Begin MSDataListLib.DataCombo CboCCorrente2 
               Bindings        =   "FrmTransfBancaria.frx":06C9
               Height          =   330
               Left            =   1680
               TabIndex        =   11
               Top             =   195
               Width           =   6885
               _ExtentX        =   12144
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
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               Caption         =   "Banco:"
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
               Left            =   165
               TabIndex        =   56
               Top             =   255
               Width           =   1470
            End
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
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
               Height          =   210
               Left            =   150
               TabIndex        =   55
               Top             =   975
               Width           =   1485
            End
            Begin VB.Label Label10 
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
               Height          =   210
               Left            =   75
               TabIndex        =   54
               Top             =   615
               Width           =   1560
            End
         End
         Begin MSComCtl2.DTPicker DtpDtTransf 
            Height          =   315
            Left            =   2055
            TabIndex        =   1
            Top             =   240
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            DateIsNull      =   -1  'True
            Format          =   24576001
            CurrentDate     =   37460
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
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
            Height          =   225
            Left            =   480
            TabIndex        =   48
            Top             =   675
            Width           =   1560
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Data Transferência:"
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
            Left            =   270
            TabIndex        =   47
            Top             =   255
            Width           =   1770
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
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
            Height          =   225
            Left            =   3495
            TabIndex        =   46
            Top             =   270
            Width           =   720
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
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
            Height          =   225
            Left            =   6720
            TabIndex        =   45
            Top             =   255
            Width           =   675
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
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
            Height          =   225
            Left            =   900
            TabIndex        =   44
            Top             =   3870
            Width           =   885
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            Caption         =   "Doc. Pagto.:"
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
            Left            =   6270
            TabIndex        =   43
            Top             =   675
            Width           =   1125
         End
      End
      Begin Threed.SSFrame FraComplemento 
         Height          =   3225
         Left            =   -74835
         TabIndex        =   35
         Top             =   1350
         Width           =   8925
         _Version        =   65536
         _ExtentX        =   15743
         _ExtentY        =   5689
         _StockProps     =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.TextBox TxtDocPagtoCompl 
            Height          =   315
            Left            =   7125
            MaxLength       =   50
            TabIndex        =   25
            Top             =   881
            Width           =   1590
         End
         Begin VB.TextBox TxtVlCompl 
            Height          =   315
            Left            =   1845
            MaxLength       =   50
            TabIndex        =   22
            Top             =   315
            Width           =   1335
         End
         Begin VB.ComboBox CboTipoPagCompl 
            Height          =   315
            ItemData        =   "FrmTransfBancaria.frx":06E8
            Left            =   1845
            List            =   "FrmTransfBancaria.frx":0701
            Style           =   2  'Dropdown List
            TabIndex        =   24
            Top             =   881
            Width           =   3090
         End
         Begin VB.ComboBox CboStatusCompl 
            Height          =   315
            ItemData        =   "FrmTransfBancaria.frx":075B
            Left            =   5640
            List            =   "FrmTransfBancaria.frx":0765
            Style           =   2  'Dropdown List
            TabIndex        =   23
            Top             =   315
            Width           =   3090
         End
         Begin MSDataListLib.DataCombo CboHistCompl 
            Bindings        =   "FrmTransfBancaria.frx":0783
            Height          =   315
            Left            =   1845
            TabIndex        =   30
            Top             =   2610
            Width           =   6480
            _ExtentX        =   11430
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            ListField       =   "hist_tx_descricao"
            BoundColumn     =   "hist_cd_codigo"
            Text            =   ""
         End
         Begin MSMask.MaskEdBox MskConta2 
            Height          =   330
            Left            =   1845
            TabIndex        =   28
            Top             =   2025
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   582
            _Version        =   393216
            PromptInclude   =   0   'False
            MaxLength       =   7
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo CboPlanoContas2 
            Bindings        =   "FrmTransfBancaria.frx":079E
            Height          =   330
            Left            =   2775
            TabIndex        =   29
            Top             =   2025
            Width           =   5955
            _ExtentX        =   10504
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
         Begin Threed.SSCommand CmdLimparHistorico2 
            Height          =   330
            Left            =   8355
            TabIndex        =   31
            Top             =   2595
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            Enabled         =   0   'False
            MouseIcon       =   "FrmTransfBancaria.frx":07B5
            Picture         =   "FrmTransfBancaria.frx":0C07
         End
         Begin MSMask.MaskEdBox MskPcr2 
            Height          =   330
            Left            =   1845
            TabIndex        =   26
            Top             =   1440
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   20
            PromptChar      =   " "
         End
         Begin MSDataListLib.DataCombo CboPcr2 
            Bindings        =   "FrmTransfBancaria.frx":0D19
            Height          =   330
            Left            =   2790
            TabIndex        =   27
            Top             =   1440
            Width           =   5955
            _ExtentX        =   10504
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
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            Caption         =   "Doc. Pagto.:"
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
            Left            =   5955
            TabIndex        =   42
            Top             =   915
            Width           =   1110
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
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
            Height          =   225
            Left            =   945
            TabIndex        =   41
            Top             =   2640
            Width           =   855
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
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
            Height          =   225
            Left            =   960
            TabIndex        =   40
            Top             =   345
            Width           =   840
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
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
            Height          =   210
            Left            =   315
            TabIndex        =   39
            Top             =   2070
            Width           =   1485
         End
         Begin VB.Label Label16 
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
            Height          =   210
            Left            =   240
            TabIndex        =   38
            Top             =   1485
            Width           =   1560
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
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
            Height          =   225
            Left            =   195
            TabIndex        =   37
            Top             =   915
            Width           =   1605
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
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
            Height          =   225
            Left            =   4950
            TabIndex        =   36
            Top             =   345
            Width           =   645
         End
      End
   End
   Begin Threed.SSCommand CmdGravar 
      Height          =   330
      Left            =   2775
      TabIndex        =   32
      Top             =   4965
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
   End
   Begin Threed.SSCommand CmdDesistir 
      Height          =   330
      Left            =   5625
      TabIndex        =   33
      Top             =   4965
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2413
      _ExtentY        =   593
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
   Begin MSAdodcLib.Adodc DatContaCorrente 
      Height          =   330
      Left            =   0
      Top             =   3915
      Visible         =   0   'False
      Width           =   2265
      _ExtentX        =   3995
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
   Begin MSAdodcLib.Adodc DatConta 
      Height          =   330
      Left            =   30
      Top             =   3570
      Visible         =   0   'False
      Width           =   2265
      _ExtentX        =   3995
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
   Begin MSAdodcLib.Adodc DatPCR 
      Height          =   330
      Left            =   0
      Top             =   4290
      Visible         =   0   'False
      Width           =   2265
      _ExtentX        =   3995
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
      Caption         =   "DatPCR"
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
   Begin MSAdodcLib.Adodc DatBanco 
      Height          =   330
      Left            =   0
      Top             =   4635
      Visible         =   0   'False
      Width           =   2265
      _ExtentX        =   3995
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
      Caption         =   "DatBanco"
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
Attribute VB_Name = "FrmTransfBancaria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XContaOrigem As String 'Armazena o nº da conta origem
Dim XCCOrigem As String 'Armazena o código da conta contábil origem
Dim XPcrOrigem As String 'Armazena o código do Pcr do banco origem
Dim XContaDestino As String 'Armazena o nº da conta destino
Dim XCCDestino As String 'Armazena o código da conta contábil destino
Dim XPcrDestino As String 'Armazena o código do Pcr do banco destino
Dim XCCCompl As String 'Armazena o nº da conta contábil do complemento
Dim XPcrCompl As String 'Armazena o código do Pcr do complemento

'Variáveis utilizadas na gravação do formulário
Dim Sql As String
Dim XTipoDoc As Integer
Dim XControle As Integer
Dim XFL_CODDUPL As Long     'Armazena o código de pelo 1 das partes da duplicata para utilizar na exp. para contabilidade
Sub subPreencheCampos()
    Dim Sql As String
    Dim ResTransf As Object
    Dim Status As Integer
    Dim xcompl As Boolean
    Dim x As Integer

    xcompl = False
    TabTransfBancaria.TabEnabled(1) = False
    ChkComplemento.Enabled = False
    
    'subQOpenRecordset ResTransf, "SELECT * FROM ConsFINTransfBancaria WHERE nofi_tx_controle =" & TelaNotasFiscais.Adodc1.Recordset.Fields("nofi_tx_controle"), "Estatico"
    SubQOpenRecordset ResTransf, "SELECT * FROM ConsFINTransfBancaria WHERE nofi_tx_controle ='" & XControleTransf & "'", "Estatico"
    ResTransf.MoveFirst
    Do While Not ResTransf.EOF
        If Mid(ResTransf!nofi_nr_documento, 1, 1) = "R" Then
            xcompl = True
            ChkComplemento.Value = 1
            TabTransfBancaria.TabEnabled(1) = True
        End If
        If Not xcompl Then
            If ResTransf!nofi_tx_tipomov = "S" Then
                'Dados de NotasFiscais
                CboHistorico.Text = FunNulo(ResTransf!nofi_tx_historico)

                'Dados de Duplicatas
                DtpDtTransf.Value = Format(ResTransf!dupl_dt_vencimento, "dd/mm/yy")
                If ResTransf!dupl_tx_status = "C" Then
                    Status = 0
                ElseIf ResTransf!dupl_tx_status = "R" Then
                    Status = 1
                End If
                CboStatus.ListIndex = Status
                TxtVlTransf.Text = Format$(ResTransf!dupl_vl_valor, "standard")
                CboTipoPag.ListIndex = ((ResTransf!dupl_tx_TipoPagRec) - 1)
                TxtDocPagto.Text = FunNulo(ResTransf!dupl_tx_DocPagRec)
                CboCCorrente1.BoundText = ResTransf!coco_cd_codigo
                
                'Dados de Distribuicao
                MskPcr.Text = ResTransf!cere_cd_estruturado
                CboPcr.BoundText = ResTransf!cere_cd_estruturado
                Mskconta.Text = ResTransf!plco_cd_codreduzido
                CboPlanoContas.BoundText = ResTransf!plco_cd_codreduzido
                'MskConta2_LostFocus
            Else
                CboCCorrente2.BoundText = ResTransf!coco_cd_codigo
                'Dados de Distribuicao
                MskPcr3.Text = ResTransf!cere_cd_estruturado
                CboPcr3.BoundText = ResTransf!cere_cd_estruturado
                MskConta3.Text = ResTransf!plco_cd_codreduzido
                CboPlanoContas3.BoundText = ResTransf!plco_cd_codreduzido
            End If
        Else
            If ResTransf!nofi_tx_tipomov = "S" Then
                OptDeb.Value = True
            Else
                OptCred.Value = True
            End If
            'Dados de Duplicatas
            TxtVlCompl.Text = Format$(ResTransf!dupl_vl_valor, "standard")
            'If ResTransf!dupl_tx_status = "P" Then
            '    Status = 0
            'Else
            If ResTransf!dupl_tx_status = "C" Then
                Status = 0
            ElseIf ResTransf!dupl_tx_status = "R" Then
                Status = 1
            End If
            CboStatusCompl.ListIndex = Status
            CboTipoPagCompl.ListIndex = ((ResTransf!dupl_tx_TipoPagRec) - 1)
            TxtDocPagtoCompl.Text = FunNulo(ResTransf!dupl_tx_DocPagRec)

            'Dados de NotasFiscais
            CboHistCompl.Text = FunNulo(ResTransf!nofi_tx_historico)
            
            'Dados de Distribuicao
            'CboPcr2.BoundText = ResTransf!cere_cd_pcr
            MskPcr2.Text = ResTransf!cere_cd_estruturado
            CboPcr2.BoundText = ResTransf!cere_cd_estruturado
            MskConta2.Text = ResTransf!plco_cd_codreduzido
            CboPlanoContas2.BoundText = ResTransf!plco_cd_codreduzido
            'MskConta2_LostFocus
        End If
        ResTransf.MoveNext
    Loop
    ResTransf.Close
    FraGeral.Enabled = False
    FraComplemento.Enabled = False
    Frame2.Enabled = False
    CmdGravar.Enabled = False
End Sub

Function funChecarCampos() As Boolean
    funChecarCampos = True
    
    If FunObrigatorioCBOX(CboStatus, "O Status da transferência é obrigatório!") Then
        CboStatus.SetFocus
        Exit Function
    End If
    If FunObrigatorioTXT(TxtVlTransf, "O valor da transferência é obrigatório!") Then
        TxtVlTransf.SetFocus
        Exit Function
    End If
    If FunObrigatorioCBOX(CboTipoPag, "O tipo de pagamento da transferência é obrigatório!") Then
        CboTipoPag.SetFocus
        Exit Function
    End If
    If CboStatus.ItemData(CboStatus.ListIndex) = "2" And CboTipoPag.ItemData(CboTipoPag.ListIndex) = "1" Then
       If FunObrigatorioTXT(TxtDocPagto, "O documento de pagamento da transferência é obrigatório!") Then
            TxtDocPagto.SetFocus
            Exit Function
        End If
    End If
    If FunObrigatorioCBO(CboCCorrente1, "O banco origem é obrigatório!") Then
        CboCCorrente1.SetFocus
        Exit Function
    End If
    If FunObrigatorioCBO(CboCCorrente2, "O banco destino é obrigatório!") Then
        CboCCorrente2.SetFocus
        Exit Function
    End If
    
    If CboPcr.Text = "" Or CboPcr3.Text = "" Then
        MsgBox "O centro de custo é obrigatório!", vbCritical, "CAMPO OBRIGATÓRIO"
        Exit Function
    End If
    
    If ChkComplemento.Value = 1 Then
        If FunObrigatorioCBO(CboPcr2, "O centro de custo é obrigatório!") Then
            CboPcr2.SetFocus
            Exit Function
        End If
        If FunObrigatorioMSK(MskConta2, "A conta contábil é obrigatória!") Then
            MskConta2.SetFocus
            Exit Function
        End If
        If FunObrigatorioTXT(TxtVlCompl, "O valor é obrigatório!") Then
            TxtVlCompl.SetFocus
            Exit Function
        End If
    End If
    funChecarCampos = False
End Function

Sub subGravaComplemento()
    Dim XStatus As String
    Dim xNumFat As Long
    Dim XNumDoc As String
    Dim XMovimentacao As String
    Dim XNumConta As Integer
    Dim ResFormulario As Object
    
    XStatus = funVerificaStatus(CboStatusCompl.ListIndex)
    If OptDeb.Value = True Then
        XMovimentacao = "S"
    Else
        XMovimentacao = "E"
    End If
    
    'Insere um crédito ou débito na tabela de notas fiscais/duplicatas/distribuicao
    
    'Abre o banco de Dados
    SubQOpenRecordset ResFormulario, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
    ResFormulario.AddNew
                
    'Gera novo Nº de documento e de fatura
    xNumFat = FunPegaGuardaUltimo("F")
    XNumDoc = Format(FunPegaGuardaUltimo("D"), "R000000000") 'R - Rendimento
                
    ResFormulario!nofi_tx_serie = "U"
    ResFormulario!nofi_tx_status = XStatus
    ResFormulario!tido_cd_tipodoc = XTipoDoc
    ResFormulario!nofi_dt_entrada = Format$(DtpDtTransf.Value, "DD/MM/YY")
    ResFormulario!nofi_dt_emissao = Format$(DtpDtTransf.Value, "DD/MM/YY")
    ResFormulario!nofi_tx_historico = FunNulo(CboHistCompl.Text)
    ResFormulario!nofi_vl_valor = FunNuloVal(TxtVlCompl.Text)
    ResFormulario!nofi_tx_tipomov = XMovimentacao
    ResFormulario!nofi_nr_fatura = xNumFat
    ResFormulario!nofi_nr_documento = XNumDoc
    ResFormulario!nofi_tx_distribuir = "N"
    ResFormulario!nofi_tx_tipofatura = "1"
    ResFormulario!nofi_tx_controle = XControle
    ResFormulario!empr_cd_empresa = PCodEmpresa
    
    ResFormulario.Update

    Chave = ResFormulario!nofi_cd_notafiscal
    
    ResFormulario.Close
                
    If XMovimentacao = "E" Then
        XMovimentacao = "C"
    Else
        XMovimentacao = "D"
    End If
    
    'Distribuição
    Sql = "INSERT INTO Distribuicao (nofi_cd_notafiscal,plco_cd_conta,cere_cd_pcr,dist_vl_valor)" & _
                      " VALUES (" & Chave & ",'" & XCCCompl & "','" & XPcrCompl & "'," & FunNuloVal(FunTrataFloat(TxtVlCompl.Text)) & ")"
    Conexao.Execute Sql
                            
    XNumConta = CboCCorrente1.BoundText 'banco origem
    
    'Duplicata
    Sql = "INSERT INTO Duplicatas (dupl_nr_duplicata,dupl_tx_debcred,dupl_tx_status,dupl_dt_vencimento,dupl_vl_valor," & _
       "dupl_dt_pagrec, dupl_tx_tipopagrec,dupl_tx_docpagrec,coco_cd_codigo, dupl_nr_fatura)" & _
       " VALUES ('U','" & XMovimentacao & "','" & FunNulo(XStatus) & "'," & FunNuloData(DtpDtTransf.Value, NomeSgbd) & "," & FunNuloVal(FunTrataFloat(TxtVlCompl.Text)) & "," & _
       "" & FunNuloData(DtpDtTransf.Value, NomeSgbd) & ",'" & CStr(CboTipoPagCompl.ItemData(CboTipoPagCompl.ListIndex)) & "','" & FunNulo(TxtDocPagtoCompl.Text) & "'," & XNumConta & ", " & xNumFat & ")"
    Conexao.Execute Sql
    
End Sub

Sub subGravaTransf()
    Dim XStatus As String
    Dim xNumFat As Long
    Dim XNumDoc As String
    Dim XMovimentacao As String
    Dim Cont As Integer
    Dim XNumConta As Integer 'Armazena o código da conta origem ou destino
    Dim ResFormulario As Object
    Dim ResDoc As Object
    Dim XConta As String
    Dim XPcr As String
    Dim XTipoPag As String
    Dim Xdoc As String
    Dim xdatapag As String
    
    XStatus = funVerificaStatus(CboStatus.ListIndex)
    If XStatus = "C" Then
        xdatapag = ""
    Else
        xdatapag = Format(DtpDtTransf.Value, "dd/mm/yyyy")
    End If

    'Obter código de documento de pagto se não for definido um e se for realizado
    If TxtDocPagto.Text = "" And XStatus = "R" Then
        Xdoc = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
    Else
        Xdoc = TxtDocPagto.Text
    End If
    
    'Obter o código do tipo de documento p/ transf.
    SubQOpenRecordset ResDoc, "SELECT tido_cd_tipodoc FROM TipoDocumentos WHERE tido_tx_sigla='TB'", "Estatico"
    XTipoDoc = ResDoc!tido_cd_tipodoc
    ResDoc.Close
    
    XControle = FunPegaGuardaUltimo("C") 'Gera um nº de controle que será o mesmo para todos os registros desta gravação
    Cont = 0
    XMovimentacao = "S"
    
    While (Cont <= 1)
        'Insere o crédito e o débito na tabela de notas fiscais/duplicatas/distribuicao
    
        'Abre o banco de Dados
        SubQOpenRecordset ResFormulario, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
        ResFormulario.AddNew
                    
        'Gera novo Nº de documento e de fatura
        xNumFat = FunPegaGuardaUltimo("F")
        XNumDoc = Format(FunPegaGuardaUltimo("D"), "A000000000")
                    
        ResFormulario!nofi_tx_serie = "U"
        ResFormulario!nofi_tx_status = XStatus
        ResFormulario!tido_cd_tipodoc = XTipoDoc
        ResFormulario!nofi_dt_entrada = Format$(DtpDtTransf.Value, "DD/MM/YY")
        ResFormulario!nofi_dt_emissao = Format$(DtpDtTransf.Value, "DD/MM/YY")
        ResFormulario!nofi_tx_historico = FunNulo(CboHistorico.Text)
        ResFormulario!nofi_vl_valor = FunNuloVal(TxtVlTransf.Text)
        ResFormulario!nofi_tx_tipomov = XMovimentacao
        ResFormulario!nofi_nr_fatura = xNumFat
        ResFormulario!nofi_nr_documento = XNumDoc
        ResFormulario!nofi_tx_distribuir = "N"
        ResFormulario!nofi_tx_tipofatura = "1"
        ResFormulario!nofi_tx_controle = XControle
        ResFormulario!empr_cd_empresa = PCodEmpresa
        
        ResFormulario.Update
    
        Chave = ResFormulario!nofi_cd_notafiscal
            
        ResFormulario.Close
                    
        XTipoPag = CboTipoPag.ItemData(CboTipoPag.ListIndex)
              
        If Cont = 0 Then
           XMovimentacao = "D"
           XNumConta = CboCCorrente1.BoundText 'Conta origem
           XConta = XCCOrigem
           XPcr = XPcrOrigem
           'Xdoc = TxtDocPagto.Text
        Else
           XMovimentacao = "C"
           XNumConta = CboCCorrente2.BoundText 'Conta Destino
           XConta = XCCDestino
           XPcr = XPcrDestino
           If XTipoPag = "4" Then 'Débito em conta
              XTipoPag = "5"
              'Xdoc = "C/C"
           Else
              'Xdoc = TxtDocPagto.Text
           End If
        End If
                    
        'Distribuição
        Sql = "INSERT INTO Distribuicao (nofi_cd_notafiscal,plco_cd_conta,cere_cd_pcr,dist_vl_valor)" & _
                          " VALUES (" & Chave & ",'" & XConta & "','" & XPcr & "'," & FunNuloVal(FunTrataFloat(TxtVlTransf.Text)) & ")"
        Conexao.Execute Sql
      
        'Duplicatas
        Sql = "INSERT INTO Duplicatas (dupl_nr_duplicata,dupl_tx_debcred,dupl_tx_status,dupl_dt_vencimento,dupl_vl_valor," & _
              "dupl_dt_pagrec,dupl_tx_tipopagrec,dupl_tx_docpagrec,coco_cd_codigo,dupl_nr_fatura)" & _
              " VALUES ('U','" & XMovimentacao & "','" & FunNulo(XStatus) & "'," & FunNuloData(DtpDtTransf.Value, NomeSgbd) & "," & FunNuloVal(FunTrataFloat(TxtVlTransf.Text)) & "," & FunNuloData(xdatapag, NomeSgbd) & "," & _
              "'" & CStr(XTipoPag) & "','" & Xdoc & "'," & XNumConta & "," & xNumFat & ")"
        Conexao.Execute Sql

        Cont = Cont + 1
        XMovimentacao = "E"
    Wend
    '***********CONTABILIDADE************
    If CboStatus.Text = "Realizado" Then
        SubQOpenRecordset ResFormulario, "SELECT dupl_cd_duplicata FROM Duplicatas WHERE dupl_nr_fatura = " & xNumFat & "", Estatico
        XFL_CODDUPL = ResFormulario!dupl_cd_duplicata
        ResFormulario.Close
    End If
    '************************************
End Sub

Sub subPrepararInsercao()
    'Tab 0
    
    DtpDtTransf.Value = Format$(Now, "DD/MM/YY")
    CboStatus.ListIndex = 0
    TxtVlTransf.Text = ""
    CboTipoPag.ListIndex = 0
    CboTipoPag.RemoveItem (1)
    CboTipoPag.RemoveItem (1)
    CboTipoPag.RemoveItem (1)
    CboTipoPag.RemoveItem (2)
    CboCCorrente1.Text = ""
    CboCCorrente2.Text = ""
    CboHistorico.Text = ""
    TxtDocPagto.Text = ""
    MskPcr.Mask = ""
    MskPcr.Text = ""
    MskPcr.Mask = pPCRmascara
    MskPcr3.Mask = ""
    MskPcr3.Text = ""
    MskPcr3.Mask = pPCRmascara

    
    'Tab 1
    
    OptCred.Value = True
    OptDeb.Value = False
    CboStatusCompl.ListIndex = 0
    CboTipoPagCompl.ListIndex = 0
    CboTipoPagCompl.RemoveItem (1)
    CboTipoPagCompl.RemoveItem (1)
    CboTipoPagCompl.RemoveItem (1)
    MskPcr2.Mask = ""
    MskPcr2.Text = ""
    MskPcr2.Mask = pPCRmascara
    MskConta2.Text = ""
    CboPlanoContas2.Text = ""
    CboPcr2.Text = ""
    TxtVlCompl.Text = ""
    CboHistCompl.Text = ""
    TxtDocPagtoCompl.Text = ""
    
End Sub

Function funVerificaStatus(Status As Integer) As String
    If Status = 0 Then 'Compromissado
            funVerificaStatus = "C"
    ElseIf Status = 1 Then 'Realizado
            funVerificaStatus = "R"
    End If
End Function

Private Sub CboCCorrente1_Change()
   If CboCCorrente1.Text <> "" Then
        DatContaCorrente.Recordset.Bookmark = CboCCorrente1.SelectedItem
        XContaOrigem = DatContaCorrente.Recordset.Fields("coco_tx_conta")
        DatConta.Recordset.MoveFirst
        DatConta.Recordset.Find "plco_cd_conta =" & DatContaCorrente.Recordset.Fields("plco_cd_conta")
        XCCOrigem = DatContaCorrente.Recordset.Fields("plco_cd_conta")
        Mskconta.Text = DatConta.Recordset.Fields("plco_cd_codreduzido")
        CboPlanoContas.BoundText = Mskconta.Text
        Mskconta.Enabled = False
        CboPlanoContas.Enabled = False
   End If
End Sub

Private Sub CboCCorrente2_Change()
   If CboCCorrente2.Text <> "" Then
        DatContaCorrente.Recordset.Bookmark = CboCCorrente2.SelectedItem
        XContaDestino = DatContaCorrente.Recordset.Fields("coco_tx_conta")
        DatConta.Recordset.MoveFirst
        DatConta.Recordset.Find "plco_cd_conta =" & DatContaCorrente.Recordset.Fields("plco_cd_conta")
        XCCDestino = DatConta.Recordset.Fields("plco_cd_conta")
        MskConta3.Text = DatConta.Recordset.Fields("plco_cd_codreduzido")
        CboPlanoContas3.BoundText = MskConta3.Text
        MskConta3.Enabled = False
        CboPlanoContas3.Enabled = False
   End If
End Sub

Private Sub CboHistorico_GotFocus()
    CboHistorico.Text = "Transf. Bancária da C/C " & XContaOrigem & " para C/C " & XContaDestino
End Sub


Private Sub CboHistorico_KeyPress(KeyAscii As Integer)
    If Len(CboHistorico) = 50 Then
        If KeyAscii <> 8 And CboHistorico.SelLength = 0 Then
            KeyAscii = 0
            Beep
        End If
    End If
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
        XPcrOrigem = DatPcr.Recordset.Fields("cere_cd_pcr")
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
        XPcrCompl = DatPcr.Recordset.Fields("cere_cd_pcr")
    End If
End Sub

Private Sub CboPcr3_Change()
    If CboPcr3.Text <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr3.SelectedItem
        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPcr3.BoundText = MskPcr3.Text
            CboPcr3.SetFocus
            Exit Sub
        End If
        MskPcr3.Text = CboPcr3.BoundText
        XPcrDestino = DatPcr.Recordset.Fields("cere_cd_pcr")
    End If
End Sub

Private Sub CboPlanoContas_Change()
'    If CboPlanoContas.Text <> "" Then
'        DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
'        If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
'            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
'            CboPlanoContas.BoundText = MskConta.Text  '? Não deveria permitir gravar uma conta que não é analítica
'            CboPlanoContas.SetFocus
'            Exit Sub
'        End If
'        MskConta.Text = CboPlanoContas.BoundText
'        XCCOrigem = DatConta.Recordset.Fields("plco_cd_conta")
'    End If
End Sub

Private Sub CboPlanoContas2_Change()
    If CboPlanoContas2.Text <> "" Then
        DatConta.Recordset.Bookmark = CboPlanoContas2.SelectedItem
        If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPlanoContas2.BoundText = MskConta2.Text
            CboPlanoContas2.SetFocus
            Exit Sub
        End If
        MskConta2.Text = CboPlanoContas2.BoundText
        XCCCompl = DatConta.Recordset.Fields("plco_cd_conta")
        
        If MskConta2.Text = Mskconta.Text Or MskConta2.Text = MskConta3.Text Then
            MsgBox "A conta contábil do Complemento não pode ser igual à conta de um dos bancos.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskConta2.Text = ""
            CboPlanoContas2.Text = ""
            MskConta2.SetFocus
        End If
    End If
End Sub

Private Sub CboPlanoContas3_Change()
'    If CboPlanoContas3.Text <> "" Then
'        DatConta.Recordset.Bookmark = CboPlanoContas3.SelectedItem
'        If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
'            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
'            CboPlanoContas3.BoundText = MskConta3.Text
'            CboPlanoContas3.SetFocus
'            Exit Sub
'        End If
'        MskConta3.Text = CboPlanoContas3.BoundText
'        XCCDestino = DatConta.Recordset.Fields("plco_cd_conta")
'    End If

End Sub

Private Sub CboStatus_LostFocus()
    'If CboStatus.ListIndex = 1 And (CboTipoPag.ItemData(CboTipoPag.ListIndex)) = "1" Then
    If CboStatus.ListIndex = 1 And (CboTipoPag.ItemData(CboTipoPag.ListIndex)) <> "6" Then 'Status = Realizado e Tipo Pag <> Dinheiro
        TxtDocPagto.Enabled = True
    Else
        TxtDocPagto.Enabled = False
    End If
End Sub


Private Sub CboStatusCompl_LostFocus()
    'If CboStatus.ListIndex = 1 And (CboTipoPag.ItemData(CboTipoPag.ListIndex)) = "1" Then
    If CboStatusCompl.ListIndex = 1 And (CboTipoPagCompl.ItemData(CboTipoPagCompl.ListIndex)) <> "6" Then 'Status = Realizado e Tipo Pag <> Dinheiro
        TxtDocPagtoCompl.Enabled = True
    Else
        TxtDocPagtoCompl.Enabled = False
    End If
End Sub


Private Sub CboTipoPag_LostFocus()
'    'If CboTipoPag.ListIndex = "4" Then
'    If (CboTipoPag.ItemData(CboTipoPag.ListIndex)) = "4" Then
'        TxtDocPagto.Text = "D/C"
'        TxtDocPagto.Enabled = False
'    ElseIf (CboTipoPag.ItemData(CboTipoPag.ListIndex)) = "1" And CboStatus.ListIndex = 1 Then
'        TxtDocPagto.Enabled = True
'    Else
'        TxtDocPagto.Enabled = False
'    End If
    If CboStatus.ListIndex = 1 And (CboTipoPag.ItemData(CboTipoPag.ListIndex)) <> "6" Then 'Status = Realizado e Tipo Pag <> Dinheiro
        TxtDocPagto.Enabled = True
    Else
        TxtDocPagto.Enabled = False
    End If
End Sub


Private Sub CboTipoPagCompl_LostFocus()
'    If (CboTipoPagCompl.ItemData(CboTipoPagCompl.ListIndex)) = "4" Then
'        TxtDocPagtoCompl.Text = "D/C"
'    ElseIf (CboTipoPagCompl.ItemData(CboTipoPagCompl.ListIndex)) = "5" Then
'        TxtDocPagtoCompl.Text = "C/C"
'    End If
    If CboStatusCompl.ListIndex = 1 And (CboTipoPagCompl.ItemData(CboTipoPagCompl.ListIndex)) <> "6" Then 'Status = Realizado e Tipo Pag <> Dinheiro
        TxtDocPagtoCompl.Enabled = True
    Else
        TxtDocPagtoCompl.Enabled = False
    End If
End Sub

Private Sub ChkComplemento_Click()
    If ChkComplemento.Value = 1 Then
       TabTransfBancaria.TabEnabled(1) = True
       MskPcr2.Text = MskPcr.Text
       CboPcr2.BoundText = CboPcr.BoundText
       'MskConta2.Text = MskConta.Text
       'CboPlanoContas2.BoundText = CboPlanoContas.BoundText
    Else
       TabTransfBancaria.TabEnabled(1) = False
       MskPcr2.Mask = ""
       MskPcr2.Text = ""
       MskPcr2.Mask = pPCRmascara
       CboPcr2.Text = ""
       MskConta2.Text = ""
       CboPlanoContas2.Text = ""
    End If
End Sub

Private Sub CmdDesistir_Click()
    Unload Me
End Sub

Private Sub CmdGravar_Click()
'    On Error GoTo TrataErro
       
    If CboCCorrente1.BoundText = CboCCorrente2.BoundText Then
        MsgBox "Não é possível transferir para a mesma conta!", vbCritical, "ATENÇÃO"
        Exit Sub
    End If
    
    If funChecarCampos Then Exit Sub
    
    Conexao.BeginTrans
    '***************CONTABILIDADE*******************
    If XGB_PQUALICONT Then 'Se possui o módulo de contabilidade
        If funMesFechado(DtpDtTransf.Value) <> "A" Then
            MsgBox "Não é possível realizar a Transferência nessa data, pois o mês contábil já foi fechado. " _
                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
            Conexao.CommitTrans
            Exit Sub
        End If
    End If
    '***********************************************
    Call subGravaTransf
    
    If ChkComplemento = 1 Then
      Call subGravaComplemento
    End If
    
    '***************CONTABILIDADE*******************
    If CboStatus.Text = "Realizado" Then 'contabiliza só se for realizado, pois não existe provisão para TB
        'SubBaseCaixa XFL_CODDUPL, DtpDtTransf, False
        SubContabilizarParcela XFL_CODDUPL, DtpDtTransf, False
    End If
    '***********************************************
    Conexao.CommitTrans
    
    TabTransfBancaria.Tab = 0
    TabTransfBancaria.TabEnabled(1) = False
    
    Unload Me
    
Exit Sub
ResumoDoErro:
    Unload Me
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Conexao.RollbackTrans
    Resume ResumoDoErro
End Sub


Private Sub CmdLimparHistorico_Click()
    CboHistorico.BoundText = 0
    CboHistorico.Text = ""
End Sub

Private Sub CmdLimparHistorico2_Click()
    CboHistCompl.BoundText = 0
    CboHistCompl.Text = ""
End Sub


Private Sub Form_Activate()
    Set Formulario = FrmTransfBancaria
End Sub

Private Sub Form_Load()
  
    subManutencaoJanelasAtivas "I", "FrmTransfBancaria"
    
    subConectarControleDadosNV DatHistorico, "SELECT * FROM Historicos ORDER BY hist_tx_descricao", Estatico
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
    subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    'subConectarControleDados DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_estruturado", Estatico
    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
    subConectarControleDadosNV DatBanco, "SELECT * FROM Bancos", Estatico
    
    ChkComplemento.Value = 0
    CmdGravar.Caption = "&Gravar"
    If XFormulario = "TelaNotasFiscais" Or XFormulario = "TelaFatura" Or XFormulario = "TelaDuplicatas" Then
        subPreencheCampos
    ElseIf XFormulario = "FrmTransfBancaria" Then
        TabTransfBancaria.TabEnabled(1) = False
        subPrepararInsercao 'Prepara os campo para a inserção
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "FrmTransfBancaria"
End Sub


Private Sub MskConta_GotFocus()
'    Call subSelecionaMSK(MskConta)
End Sub


Private Sub MskConta_LostFocus()
'    If MskConta.Text <> "" Then
'        CboPlanoContas.BoundText = MskConta.Text
'        If CboPlanoContas.Text = "" Then
'            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
'            MskConta.SetFocus
'        End If
'    End If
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
        If MskConta2.Text = Mskconta.Text Or MskConta2.Text = MskConta3.Text Then
            MsgBox "A conta contábil do Complemento não pode ser igual à conta de um dos bancos.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskConta2.Text = ""
            CboPlanoContas2.Text = ""
            MskConta2.SetFocus
        End If
    End If

End Sub


Private Sub MskConta3_GotFocus()
    'Call subSelecionaMSK(MskConta3)
End Sub


Private Sub MskConta3_LostFocus()
'    If MskConta3.Text <> "" Then
'        CboPlanoContas3.BoundText = MskConta3.Text
'        If CboPlanoContas3.Text = "" Then
'            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
'            MskConta3.SetFocus
'        End If
'    End If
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


Private Sub MskPcr3_GotFocus()
    Call subSelecionaMSK(MskPcr3)
End Sub

Private Sub MskPcr3_LostFocus()
    MskPcr3.PromptInclude = False
    If MskPcr3.Text <> "" Then
        MskPcr3.Mask = pPCRmascara
        MskPcr3.PromptInclude = True
        CboPcr3.BoundText = MskPcr3.Text
        If CboPcr3.Text = "" Then
            MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            If MskPcr3.Visible = True Then MskPcr3.SetFocus
        End If
    End If
    MskPcr3.PromptInclude = True
End Sub


Private Sub TxtDocPagto_GotFocus()
    If CboTipoPag.ListIndex = 3 Or CboTipoPag.ListIndex = 4 Or CboTipoPag.ListIndex = 5 Then
        TxtDocPagto.Enabled = False
    Else
        TxtDocPagto.Enabled = True
    End If
End Sub

Private Sub TxtDocPagto_LostFocus()
    If CboTipoPag.ListIndex = 0 Then
        TxtDocPagto.Text = Format(TxtDocPagto, "0000000")
    End If
End Sub


Private Sub TxtDocPagtoCompl_GotFocus()
    If CboTipoPagCompl.ListIndex = 3 Or CboTipoPagCompl.ListIndex = 4 Or CboTipoPagCompl.ListIndex = 5 Then
        TxtDocPagtoCompl.Enabled = False
    Else
        TxtDocPagtoCompl.Enabled = True
    End If
End Sub


Private Sub TxtVlCompl_LostFocus()
    TxtVlCompl.Text = Format$(TxtVlCompl.Text, "standard")
End Sub


Private Sub TxtVlTransf_KeyPress(KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub


Private Sub TxtVlTransf_LostFocus()
    If IsNumeric(TxtVlTransf.Text) Then
        TxtVlTransf.Text = Format$(TxtVlTransf.Text, "##,##0.00")
    Else
        TxtVlTransf.Text = ""
    End If
End Sub


