VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmNotasFiscais 
   Caption         =   "Cadastro de Nota Fiscal Fatura de Serviço"
   ClientHeight    =   5310
   ClientLeft      =   60
   ClientTop       =   1920
   ClientWidth     =   9420
   LinkTopic       =   "Form1"
   ScaleHeight     =   5310
   ScaleWidth      =   9420
   StartUpPosition =   2  'CenterScreen
   Begin Threed.SSPanel panImportacao 
      Height          =   1305
      Left            =   2160
      TabIndex        =   147
      Top             =   1560
      Visible         =   0   'False
      Width           =   4815
      _Version        =   65536
      _ExtentX        =   8493
      _ExtentY        =   2293
      _StockProps     =   15
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   17.93
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Begin VB.CommandButton CmdConfirmarImportacao 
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
         Left            =   2200
         TabIndex        =   150
         Top             =   720
         Width           =   1140
      End
      Begin VB.CommandButton CmdSairImportacao 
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
         Left            =   3450
         TabIndex        =   149
         Top             =   750
         Width           =   1140
      End
      Begin VB.ComboBox CboOrigem 
         Height          =   315
         ItemData        =   "FrmNotasFiscais.frx":0000
         Left            =   960
         List            =   "FrmNotasFiscais.frx":0031
         TabIndex        =   148
         Top             =   240
         Width           =   3615
      End
      Begin VB.Label Label3 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Origem:"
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
         Left            =   250
         TabIndex        =   151
         Top             =   240
         Width           =   735
      End
   End
   Begin Threed.SSPanel pandescontos 
      Height          =   2535
      Left            =   840
      TabIndex        =   105
      Top             =   1080
      Visible         =   0   'False
      Width           =   6855
      _Version        =   65536
      _ExtentX        =   12091
      _ExtentY        =   4471
      _StockProps     =   15
      ForeColor       =   16711680
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Enabled         =   0   'False
      Begin VB.TextBox TxtObservacaoDesconto 
         Height          =   735
         Left            =   1560
         MaxLength       =   200
         MultiLine       =   -1  'True
         TabIndex        =   157
         Top             =   1200
         Width           =   4995
      End
      Begin VB.TextBox TxtValorDesconto 
         Height          =   315
         Left            =   4800
         TabIndex        =   108
         Top             =   720
         Width           =   1755
      End
      Begin VB.CommandButton CmdSairDesconto 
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
         Left            =   5400
         TabIndex        =   107
         Top             =   2040
         Width           =   1140
      End
      Begin VB.CommandButton CmdConfirmaDesconto 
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
         Left            =   4080
         TabIndex        =   106
         Top             =   2040
         Width           =   1140
      End
      Begin MSAdodcLib.Adodc DatDescontosNF 
         Height          =   330
         Left            =   2400
         Top             =   240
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
         Caption         =   "DatDescontosNF"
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
      Begin MSDataListLib.DataCombo CboDescontos 
         Bindings        =   "FrmNotasFiscais.frx":00C7
         DataField       =   "desc_tx_tipo"
         Height          =   315
         Left            =   1575
         TabIndex        =   109
         Top             =   240
         Width           =   4995
         _ExtentX        =   8811
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desc_tx_descricao"
         BoundColumn     =   "desc_cd_desconto"
         Text            =   ""
      End
      Begin MSComCtl2.DTPicker DtpVencDesconto 
         Height          =   315
         Left            =   1575
         TabIndex        =   110
         Top             =   705
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   556
         _Version        =   393216
         DateIsNull      =   -1  'True
         Format          =   81526785
         CurrentDate     =   37460
      End
      Begin VB.Label LblObservacaoDesconto 
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "Observação:"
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
         TabIndex        =   156
         Top             =   1200
         Width           =   1125
      End
      Begin VB.Label LblVencimento3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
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
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   360
         TabIndex        =   113
         Top             =   735
         Width           =   1125
      End
      Begin VB.Label LblDesconto 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Descontos:"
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
         Left            =   360
         TabIndex        =   112
         Top             =   240
         Width           =   1125
      End
      Begin VB.Label LblVlDesc 
         Alignment       =   1  'Right Justify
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
         Height          =   255
         Left            =   3645
         TabIndex        =   111
         Top             =   735
         Width           =   1125
      End
   End
   Begin Threed.SSPanel PanItens 
      Height          =   2190
      Left            =   120
      TabIndex        =   75
      Top             =   1800
      Visible         =   0   'False
      Width           =   9060
      _Version        =   65536
      _ExtentX        =   15981
      _ExtentY        =   3863
      _StockProps     =   15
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
      Begin VB.TextBox TxtQtdItem 
         Height          =   315
         Left            =   5370
         MaxLength       =   2
         TabIndex        =   76
         Top             =   120
         Width           =   630
      End
      Begin VB.TextBox TxtDescricaoItem 
         Height          =   1020
         Left            =   120
         MaxLength       =   800
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   80
         Top             =   720
         Width           =   8775
      End
      Begin VB.CommandButton CmdConfItem 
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
         Height          =   300
         Left            =   6600
         TabIndex        =   82
         Top             =   1800
         Width           =   1095
      End
      Begin VB.CommandButton CmdSairItem 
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
         Height          =   300
         Left            =   7860
         TabIndex        =   84
         Top             =   1800
         Width           =   1095
      End
      Begin VB.TextBox TxtValorItem 
         Height          =   330
         Left            =   7395
         TabIndex        =   78
         Top             =   120
         Width           =   1470
      End
      Begin VB.Label LblDescricaoItem 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   81
         Top             =   480
         Width           =   990
      End
      Begin VB.Label LblQtdItem 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Quantidade:"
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
         Left            =   4260
         TabIndex        =   79
         Top             =   180
         Width           =   1050
      End
      Begin VB.Label LblValorItem 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Unitário:"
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
         Left            =   6000
         TabIndex        =   77
         Top             =   120
         Width           =   1335
      End
   End
   Begin MSAdodcLib.Adodc DatContrato 
      Height          =   330
      Left            =   3180
      Top             =   6300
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
   Begin MSAdodcLib.Adodc DatHistorico 
      Height          =   330
      Left            =   3180
      Top             =   5880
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
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   2000
      Top             =   5460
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
      Left            =   120
      Top             =   5460
      Visible         =   0   'False
      Width           =   2955
      _ExtentX        =   5212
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
   Begin Threed.SSCommand CmdDesistir 
      Height          =   330
      Left            =   5400
      TabIndex        =   14
      Top             =   4860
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
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   120
      Top             =   6720
      Visible         =   0   'False
      Width           =   2955
      _ExtentX        =   5212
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
   Begin MSAdodcLib.Adodc DatConta 
      Height          =   330
      Left            =   3180
      Top             =   6720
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
   Begin MSAdodcLib.Adodc DatContaCorrente 
      Height          =   330
      Left            =   120
      Top             =   5880
      Visible         =   0   'False
      Width           =   2955
      _ExtentX        =   5212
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
   Begin MSAdodcLib.Adodc DatBancoFornecedor 
      Height          =   330
      Left            =   120
      Top             =   6300
      Visible         =   0   'False
      Width           =   2955
      _ExtentX        =   5212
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
      Caption         =   "DatBancoFornecedor"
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
   Begin Threed.SSCommand CmdNovo 
      Height          =   330
      Left            =   2520
      TabIndex        =   36
      Top             =   4860
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2408
      _ExtentY        =   582
      _StockProps     =   78
      Caption         =   "&Novo"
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
   Begin Threed.SSPanel PanDistribuicao 
      Height          =   1755
      Left            =   600
      TabIndex        =   114
      Top             =   2760
      Visible         =   0   'False
      Width           =   8745
      _Version        =   65536
      _ExtentX        =   15425
      _ExtentY        =   3096
      _StockProps     =   15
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
         Height          =   300
         Left            =   6375
         TabIndex        =   118
         Top             =   1305
         Width           =   1095
      End
      Begin VB.CommandButton CmdSairDistribuicao 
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
         Height          =   300
         Left            =   7545
         TabIndex        =   117
         Top             =   1305
         Width           =   1095
      End
      Begin VB.TextBox TxtVldistribuicao 
         Height          =   330
         Left            =   2715
         TabIndex        =   116
         Top             =   870
         Width           =   1305
      End
      Begin VB.TextBox TxtPercDistribuicao 
         Height          =   330
         Left            =   1440
         MaxLength       =   10
         TabIndex        =   115
         Top             =   870
         Width           =   600
      End
      Begin MSMask.MaskEdBox MskConta2 
         Height          =   330
         Left            =   1440
         TabIndex        =   119
         Top             =   495
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo CboPlanoContas2 
         Bindings        =   "FrmNotasFiscais.frx":00E4
         Height          =   330
         Left            =   2325
         TabIndex        =   120
         Top             =   495
         Width           =   6330
         _ExtentX        =   11165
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
      Begin MSMask.MaskEdBox MskPcr2 
         Height          =   315
         Left            =   1440
         TabIndex        =   121
         Top             =   120
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   20
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboPcr2 
         Bindings        =   "FrmNotasFiscais.frx":00FB
         Height          =   330
         Left            =   2325
         TabIndex        =   122
         Top             =   120
         Width           =   6330
         _ExtentX        =   11165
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
      Begin MSDataListLib.DataCombo CboIdentificador 
         Bindings        =   "FrmNotasFiscais.frx":0110
         Height          =   315
         Left            =   5265
         TabIndex        =   123
         Top             =   870
         Width           =   2985
         _ExtentX        =   5265
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "iden_tx_descricao"
         BoundColumn     =   "iden_cd_Projeto"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparIdentif2 
         Height          =   315
         Left            =   8280
         TabIndex        =   124
         Top             =   870
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmNotasFiscais.frx":012F
         Picture         =   "FrmNotasFiscais.frx":0581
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
         Left            =   75
         TabIndex        =   129
         Top             =   540
         Width           =   1350
      End
      Begin VB.Label LblCR 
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
         Left            =   -285
         TabIndex        =   128
         Top             =   150
         Width           =   1695
      End
      Begin VB.Label LblVlDist 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Valor :"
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
         Left            =   1890
         TabIndex        =   127
         Top             =   915
         Width           =   810
      End
      Begin VB.Label LblPercentual 
         BackStyle       =   0  'Transparent
         Caption         =   "Percentual:"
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
         Left            =   435
         TabIndex        =   126
         Top             =   915
         Width           =   1080
      End
      Begin VB.Label LblIdentificador 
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
         Left            =   4095
         TabIndex        =   125
         Top             =   915
         Width           =   1155
      End
   End
   Begin Threed.SSPanel PnlCompDuplicata 
      Height          =   2325
      Left            =   540
      TabIndex        =   83
      Top             =   1080
      Visible         =   0   'False
      Width           =   8295
      _Version        =   65536
      _ExtentX        =   14631
      _ExtentY        =   4101
      _StockProps     =   15
      ForeColor       =   16711680
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "System"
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
      Enabled         =   0   'False
      Begin VB.CommandButton CmdConfirmaduplicata 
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
         Left            =   5700
         TabIndex        =   99
         Top             =   1875
         Width           =   1140
      End
      Begin VB.CommandButton CmdSairDuplicata 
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
         Left            =   7005
         TabIndex        =   98
         Top             =   1875
         Width           =   1140
      End
      Begin Threed.SSPanel PanPagto2 
         Height          =   1545
         Left            =   60
         TabIndex        =   85
         Top             =   150
         Width           =   8145
         _Version        =   65536
         _ExtentX        =   14367
         _ExtentY        =   2725
         _StockProps     =   15
         BackColor       =   14737632
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Begin VB.ComboBox CboStatusduplicata 
            Height          =   315
            ItemData        =   "FrmNotasFiscais.frx":0693
            Left            =   6180
            List            =   "FrmNotasFiscais.frx":069D
            Style           =   2  'Dropdown List
            TabIndex        =   90
            Top             =   105
            Width           =   1935
         End
         Begin VB.ComboBox CboTipoPagto2 
            Height          =   315
            ItemData        =   "FrmNotasFiscais.frx":06BB
            Left            =   1875
            List            =   "FrmNotasFiscais.frx":06D4
            Style           =   2  'Dropdown List
            TabIndex        =   89
            Top             =   570
            Width           =   3000
         End
         Begin VB.TextBox TxtValorDuplicata 
            Height          =   315
            Left            =   3465
            TabIndex        =   88
            Top             =   105
            Width           =   1605
         End
         Begin VB.TextBox TxtDuplicata 
            Height          =   315
            Left            =   1860
            MaxLength       =   1
            TabIndex        =   87
            Top             =   105
            Width           =   630
         End
         Begin VB.TextBox TxtDocPagto2 
            Height          =   315
            Left            =   6600
            MaxLength       =   7
            TabIndex        =   86
            Top             =   570
            Width           =   1515
         End
         Begin MSDataListLib.DataCombo CboCCorrente2 
            Bindings        =   "FrmNotasFiscais.frx":072E
            Height          =   330
            Left            =   1860
            TabIndex        =   91
            Top             =   1050
            Width           =   6270
            _ExtentX        =   11060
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
         Begin VB.Label LblStatus3 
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
            Height          =   315
            Left            =   5355
            TabIndex        =   97
            Top             =   120
            Width           =   765
         End
         Begin VB.Label LblCCorrente2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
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
            Height          =   315
            Left            =   420
            TabIndex        =   96
            Top             =   1050
            Width           =   1365
         End
         Begin VB.Label LblTipoPagamento 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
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
            Height          =   315
            Left            =   120
            TabIndex        =   95
            Top             =   585
            Width           =   1725
         End
         Begin VB.Label LblValordupl 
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
            Height          =   255
            Left            =   2865
            TabIndex        =   94
            Top             =   120
            Width           =   615
         End
         Begin VB.Label LblCodDupl 
            BackStyle       =   0  'Transparent
            Caption         =   "Código:"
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
            Left            =   1140
            TabIndex        =   93
            Top             =   135
            Width           =   720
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
            Left            =   4740
            TabIndex        =   92
            Top             =   585
            Width           =   1815
         End
      End
      Begin Threed.SSPanel PanDatas 
         Height          =   495
         Left            =   120
         TabIndex        =   100
         Top             =   1725
         Width           =   5385
         _Version        =   65536
         _ExtentX        =   9499
         _ExtentY        =   873
         _StockProps     =   15
         BackColor       =   14737632
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin MSComCtl2.DTPicker DtpVencimento 
            Height          =   315
            Left            =   1215
            TabIndex        =   101
            Top             =   90
            Width           =   1290
            _ExtentX        =   2275
            _ExtentY        =   556
            _Version        =   393216
            DateIsNull      =   -1  'True
            Format          =   81526785
            CurrentDate     =   37460
         End
         Begin MSComCtl2.DTPicker DtpPagamento 
            Height          =   315
            Left            =   3855
            TabIndex        =   102
            Top             =   105
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   81526785
            CurrentDate     =   37603
         End
         Begin VB.Label LblPagamento 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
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
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   2520
            TabIndex        =   104
            Top             =   120
            Width           =   1245
         End
         Begin VB.Label LblVencimento2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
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
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   30
            TabIndex        =   103
            Top             =   120
            Width           =   1125
         End
      End
   End
   Begin Threed.SSCommand CmdGravar 
      Height          =   330
      Left            =   3960
      TabIndex        =   13
      Top             =   4860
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
   Begin MSComDlg.CommonDialog DlgAbrirFigura 
      Left            =   8040
      Top             =   4800
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin Threed.SSCommand CmdImportarXml 
      Height          =   330
      Left            =   100
      TabIndex        =   152
      Top             =   4860
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2408
      _ExtentY        =   582
      _StockProps     =   78
      Caption         =   "&Importar XML"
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
   Begin TabDlg.SSTab TabNotasFiscais 
      Height          =   4785
      Left            =   0
      TabIndex        =   15
      Top             =   0
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   8440
      _Version        =   393216
      Tabs            =   5
      TabsPerRow      =   5
      TabHeight       =   520
      TabCaption(0)   =   "Dados Gerais"
      TabPicture(0)   =   "FrmNotasFiscais.frx":074D
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "SSPanel1(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "PanNumDoc"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "PanStatus"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "PanNotasFiscais"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "TabItens"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).ControlCount=   5
      TabCaption(1)   =   "Duplicata"
      TabPicture(1)   =   "FrmNotasFiscais.frx":0769
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Label14"
      Tab(1).Control(1)=   "LblValorTotal"
      Tab(1).Control(2)=   "PnlDados1_1"
      Tab(1).Control(3)=   "PnlDados1"
      Tab(1).Control(4)=   "TDBGrid2"
      Tab(1).Control(5)=   "CmdExcluiduplicata"
      Tab(1).Control(6)=   "CmdAlteraduplicata"
      Tab(1).Control(7)=   "CmdInsereduplicata"
      Tab(1).ControlCount=   8
      TabCaption(2)   =   "Descontos"
      TabPicture(2)   =   "FrmNotasFiscais.frx":0785
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "CmdAlteraDesconto"
      Tab(2).Control(1)=   "CmdExcluiDesconto"
      Tab(2).Control(2)=   "CmdInsereDesconto"
      Tab(2).Control(3)=   "TDBGrid1"
      Tab(2).Control(4)=   "PnlDados2"
      Tab(2).Control(5)=   "PnlDados2_2"
      Tab(2).ControlCount=   6
      TabCaption(3)   =   "Apropriação"
      TabPicture(3)   =   "FrmNotasFiscais.frx":07A1
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "LblContrato"
      Tab(3).Control(1)=   "CboContrato"
      Tab(3).Control(2)=   "PnlDados3_3"
      Tab(3).Control(3)=   "PnlDados3"
      Tab(3).Control(4)=   "TabApropriacao"
      Tab(3).Control(5)=   "FraTipoApropriacao"
      Tab(3).Control(6)=   "chbExibirContratosInativos"
      Tab(3).ControlCount=   7
      TabCaption(4)   =   "Documentos"
      TabPicture(4)   =   "FrmNotasFiscais.frx":07BD
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "LblNomeArquivo"
      Tab(4).Control(1)=   "Label1"
      Tab(4).Control(2)=   "Label2"
      Tab(4).Control(3)=   "Label4"
      Tab(4).Control(4)=   "Label5"
      Tab(4).Control(5)=   "txtArquivoCRINSS"
      Tab(4).Control(6)=   "TxtArquivoRM"
      Tab(4).Control(7)=   "txtArquivoNF"
      Tab(4).Control(8)=   "TxtArquivoBM"
      Tab(4).Control(9)=   "CmdProcurarBM"
      Tab(4).Control(10)=   "CmdProcurarNF"
      Tab(4).Control(11)=   "CmdVisualizarBM"
      Tab(4).Control(12)=   "CmdVisualizarNF"
      Tab(4).Control(13)=   "CmdVisualizarRM"
      Tab(4).Control(14)=   "CmdProcurarRM"
      Tab(4).Control(15)=   "txtArquivoCRISS"
      Tab(4).Control(16)=   "CmdProcurarCRISS"
      Tab(4).Control(17)=   "CmdVisualizarCRISS"
      Tab(4).Control(18)=   "CmdProcurarCRINSS"
      Tab(4).Control(19)=   "CmdVisualizarCRINSS"
      Tab(4).ControlCount=   20
      Begin VB.CommandButton CmdVisualizarCRINSS 
         Caption         =   "Visualizar"
         Height          =   375
         Left            =   -67080
         TabIndex        =   160
         Top             =   4080
         Width           =   1215
      End
      Begin VB.CommandButton CmdProcurarCRINSS 
         Caption         =   "Procurar..."
         Height          =   375
         Left            =   -68400
         TabIndex        =   159
         Top             =   4080
         Width           =   1215
      End
      Begin VB.CommandButton CmdVisualizarCRISS 
         Caption         =   "Visualizar"
         Height          =   375
         Left            =   -67080
         TabIndex        =   155
         Top             =   3360
         Width           =   1215
      End
      Begin VB.CommandButton CmdProcurarCRISS 
         Caption         =   "Procurar..."
         Height          =   375
         Left            =   -68400
         TabIndex        =   154
         Top             =   3360
         Width           =   1215
      End
      Begin Threed.SSPanel txtArquivoCRISS 
         DataField       =   "Logomarca"
         DataSource      =   "DataPadroes"
         Height          =   375
         Left            =   -74880
         TabIndex        =   145
         Top             =   3360
         Width           =   6150
         _Version        =   65536
         _ExtentX        =   10848
         _ExtentY        =   661
         _StockProps     =   15
         BackColor       =   12632256
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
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
      Begin VB.CheckBox chbExibirContratosInativos 
         Caption         =   "Exibir Contratos Inativos"
         Height          =   255
         Left            =   -73920
         TabIndex        =   146
         Top             =   1440
         Width           =   2895
      End
      Begin VB.CommandButton CmdProcurarRM 
         Caption         =   "Procurar..."
         Height          =   375
         Left            =   -68400
         TabIndex        =   142
         Top             =   1920
         Width           =   1215
      End
      Begin VB.CommandButton CmdVisualizarRM 
         Caption         =   "Visualizar"
         Height          =   375
         Left            =   -67080
         TabIndex        =   141
         Top             =   1920
         Width           =   1215
      End
      Begin VB.CommandButton CmdVisualizarNF 
         Caption         =   "Visualizar"
         Height          =   375
         Left            =   -67080
         TabIndex        =   140
         Top             =   2640
         Width           =   1215
      End
      Begin VB.CommandButton CmdVisualizarBM 
         Caption         =   "Visualizar"
         Height          =   375
         Left            =   -67080
         TabIndex        =   139
         Top             =   1200
         Width           =   1215
      End
      Begin VB.CommandButton CmdProcurarNF 
         Caption         =   "Procurar..."
         Height          =   375
         Left            =   -68400
         TabIndex        =   136
         Top             =   2640
         Width           =   1215
      End
      Begin VB.CommandButton CmdProcurarBM 
         Caption         =   "Procurar..."
         Height          =   375
         Left            =   -68400
         TabIndex        =   133
         Top             =   1200
         Width           =   1215
      End
      Begin TabDlg.SSTab TabItens 
         Height          =   2205
         Left            =   150
         TabIndex        =   67
         Top             =   2475
         Width           =   9135
         _ExtentX        =   16113
         _ExtentY        =   3889
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "Itens da Nota"
         TabPicture(0)   =   "FrmNotasFiscais.frx":07D9
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "GrdItensNota"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "FraTotalItens"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "CmdAltItem"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "CmdExcItem"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "CmdInsItem"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).ControlCount=   5
         TabCaption(1)   =   "Observação"
         TabPicture(1)   =   "FrmNotasFiscais.frx":07F5
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "TxtObservacao"
         Tab(1).ControlCount=   1
         Begin VB.TextBox TxtObservacao 
            Height          =   1800
            Left            =   -74880
            MultiLine       =   -1  'True
            TabIndex        =   74
            Top             =   360
            Width           =   8900
         End
         Begin VB.CommandButton CmdInsItem 
            Caption         =   "Ins&erir"
            Height          =   285
            Left            =   7965
            TabIndex        =   72
            Top             =   390
            Width           =   1080
         End
         Begin VB.CommandButton CmdExcItem 
            Caption         =   "Excl&uir"
            Height          =   285
            Left            =   7965
            TabIndex        =   71
            Top             =   1080
            Width           =   1080
         End
         Begin VB.CommandButton CmdAltItem 
            Caption         =   "&Al&terar"
            Height          =   285
            Left            =   7965
            TabIndex        =   70
            Top             =   735
            Width           =   1080
         End
         Begin VB.Frame FraTotalItens 
            Caption         =   "Total Itens"
            Height          =   600
            Left            =   7950
            TabIndex        =   68
            Top             =   1515
            Width           =   1110
            Begin VB.Label LblTotalItens 
               Alignment       =   1  'Right Justify
               BorderStyle     =   1  'Fixed Single
               ForeColor       =   &H00000080&
               Height          =   285
               Left            =   60
               TabIndex        =   69
               Top             =   255
               Width           =   990
            End
         End
         Begin TrueDBGrid70.TDBGrid GrdItensNota 
            Height          =   1725
            Left            =   120
            TabIndex        =   73
            Top             =   390
            Width           =   7770
            _ExtentX        =   13705
            _ExtentY        =   3043
            _LayoutType     =   4
            _RowHeight      =   16
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Cód. Item"
            Columns(0).DataField=   ""
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Qtd."
            Columns(1).DataField=   ""
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(2)._VlistStyle=   0
            Columns(2)._MaxComboItems=   5
            Columns(2).Caption=   "Descrição"
            Columns(2).DataField=   ""
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   0
            Columns(3)._MaxComboItems=   5
            Columns(3).Caption=   "Valor"
            Columns(3).DataField=   ""
            Columns(3).NumberFormat=   "Standard"
            Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(4)._VlistStyle=   0
            Columns(4)._MaxComboItems=   5
            Columns(4).Caption=   "Valor Total"
            Columns(4).DataField=   ""
            Columns(4).NumberFormat=   "Standard"
            Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   5
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).Locked=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColMove=   -1  'True
            Splits(0).DividerColor=   12632256
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=5"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=1482"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1402"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1049105"
            Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(8)=   "Column(1).Width=847"
            Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=767"
            Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=1049105"
            Splits(0)._ColumnProps(13)=   "Column(1).WrapText=1"
            Splits(0)._ColumnProps(14)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(15)=   "Column(2).Width=6191"
            Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=6112"
            Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
            Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=1049104"
            Splits(0)._ColumnProps(20)=   "Column(2).WrapText=1"
            Splits(0)._ColumnProps(21)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(22)=   "Column(2)._MinWidth=86574240"
            Splits(0)._ColumnProps(23)=   "Column(3).Width=2275"
            Splits(0)._ColumnProps(24)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(25)=   "Column(3)._WidthInPix=2196"
            Splits(0)._ColumnProps(26)=   "Column(3)._EditAlways=0"
            Splits(0)._ColumnProps(27)=   "Column(3)._ColStyle=1049106"
            Splits(0)._ColumnProps(28)=   "Column(3).WrapText=1"
            Splits(0)._ColumnProps(29)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(30)=   "Column(3)._MinWidth=86573588"
            Splits(0)._ColumnProps(31)=   "Column(4).Width=2064"
            Splits(0)._ColumnProps(32)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(33)=   "Column(4)._WidthInPix=1984"
            Splits(0)._ColumnProps(34)=   "Column(4)._EditAlways=0"
            Splits(0)._ColumnProps(35)=   "Column(4)._ColStyle=1057298"
            Splits(0)._ColumnProps(36)=   "Column(4).WrapText=1"
            Splits(0)._ColumnProps(37)=   "Column(4).Order=5"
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
            DeadAreaBackColor=   -2147483633
            RowDividerColor =   12632256
            RowSubDividerColor=   12632256
            DirectionAfterEnter=   1
            MaxRows         =   250000
            _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
            _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
            _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
            _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
            _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=48,.bold=0,.fontsize=825,.italic=0"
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
            _StyleDefs(24)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
            _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
            _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
            _StyleDefs(27)  =   "Splits(0).FooterStyle:id=45,.parent=3"
            _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
            _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
            _StyleDefs(30)  =   "Splits(0).EditorStyle:id=47,.parent=7"
            _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
            _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
            _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
            _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
            _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
            _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=20,.parent=43,.alignment=2"
            _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=17,.parent=44,.alignment=2"
            _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=18,.parent=45"
            _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=19,.parent=47"
            _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=16,.parent=43,.alignment=2"
            _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=13,.parent=44,.alignment=2"
            _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=14,.parent=45"
            _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=15,.parent=47"
            _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=32,.parent=43,.alignment=0,.valignment=2"
            _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=44,.alignment=2"
            _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=45"
            _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=47"
            _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=58,.parent=43,.alignment=1,.valignment=2"
            _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=55,.parent=44,.alignment=2"
            _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=56,.parent=45"
            _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=57,.parent=47"
            _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=24,.parent=43,.alignment=1,.locked=-1"
            _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=21,.parent=44,.alignment=2"
            _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=22,.parent=45"
            _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=23,.parent=47"
            _StyleDefs(56)  =   "Named:id=33:Normal"
            _StyleDefs(57)  =   ":id=33,.parent=0"
            _StyleDefs(58)  =   "Named:id=34:Heading"
            _StyleDefs(59)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(60)  =   ":id=34,.wraptext=-1"
            _StyleDefs(61)  =   "Named:id=35:Footing"
            _StyleDefs(62)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(63)  =   "Named:id=36:Selected"
            _StyleDefs(64)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(65)  =   "Named:id=37:Caption"
            _StyleDefs(66)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(67)  =   "Named:id=38:HighlightRow"
            _StyleDefs(68)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(69)  =   "Named:id=39:EvenRow"
            _StyleDefs(70)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(71)  =   "Named:id=40:OddRow"
            _StyleDefs(72)  =   ":id=40,.parent=33"
            _StyleDefs(73)  =   "Named:id=41:RecordSelector"
            _StyleDefs(74)  =   ":id=41,.parent=34"
            _StyleDefs(75)  =   "Named:id=42:FilterBar"
            _StyleDefs(76)  =   ":id=42,.parent=33"
         End
      End
      Begin Threed.SSFrame FraTipoApropriacao 
         Height          =   570
         Left            =   -70200
         TabIndex        =   50
         Top             =   1260
         Width           =   4350
         _Version        =   65536
         _ExtentX        =   7673
         _ExtentY        =   1005
         _StockProps     =   14
         Caption         =   "Tipo de Apropriação"
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.OptionButton OptDistribuicao 
            Caption         =   "Com Distribuição"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   240
            Left            =   2400
            TabIndex        =   52
            Top             =   240
            Width           =   1785
         End
         Begin VB.OptionButton OptApropriacao 
            Caption         =   "Apropriação Simples"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   240
            Left            =   120
            TabIndex        =   51
            Top             =   240
            Value           =   -1  'True
            Width           =   2250
         End
      End
      Begin TabDlg.SSTab TabApropriacao 
         Height          =   2820
         Left            =   -74850
         TabIndex        =   41
         Top             =   1860
         Width           =   9030
         _ExtentX        =   15928
         _ExtentY        =   4974
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "Apropriação Simples"
         TabPicture(0)   =   "FrmNotasFiscais.frx":0811
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FraApropriacao"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Com Distribuição"
         TabPicture(1)   =   "FrmNotasFiscais.frx":082D
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "CmdInsereDistribuicao"
         Tab(1).Control(1)=   "CmdRemoverDistribuicao"
         Tab(1).Control(2)=   "CmdAlteraDistribuicao"
         Tab(1).Control(3)=   "TDBGrid3"
         Tab(1).Control(4)=   "LblValorNota"
         Tab(1).Control(5)=   "Label13"
         Tab(1).Control(6)=   "LblValorTotalDistrib"
         Tab(1).Control(7)=   "Label11"
         Tab(1).ControlCount=   8
         Begin Threed.SSFrame FraApropriacao 
            Height          =   1875
            Left            =   165
            TabIndex        =   53
            Top             =   600
            Width           =   8835
            _Version        =   65536
            _ExtentX        =   15584
            _ExtentY        =   3307
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Begin MSDataListLib.DataCombo CboIdentificador2 
               Bindings        =   "FrmNotasFiscais.frx":0849
               Height          =   315
               Left            =   1635
               TabIndex        =   54
               Top             =   1365
               Width           =   3690
               _ExtentX        =   6509
               _ExtentY        =   556
               _Version        =   393216
               MatchEntry      =   -1  'True
               Style           =   2
               ListField       =   "descricao"
               BoundColumn     =   "iden_cd_Projeto"
               Text            =   ""
            End
            Begin MSMask.MaskEdBox Mskconta 
               Height          =   330
               Left            =   1635
               TabIndex        =   55
               Top             =   855
               Width           =   900
               _ExtentX        =   1588
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   7
               PromptChar      =   "_"
            End
            Begin MSDataListLib.DataCombo CboPlanoContas 
               Bindings        =   "FrmNotasFiscais.frx":0868
               Height          =   330
               Left            =   2610
               TabIndex        =   56
               Top             =   855
               Width           =   6075
               _ExtentX        =   10716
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
            Begin MSMask.MaskEdBox MskPcr 
               Height          =   330
               Left            =   1635
               TabIndex        =   57
               Top             =   330
               Width           =   900
               _ExtentX        =   1588
               _ExtentY        =   582
               _Version        =   393216
               MaxLength       =   20
               PromptChar      =   " "
            End
            Begin MSDataListLib.DataCombo CboPcr 
               Bindings        =   "FrmNotasFiscais.frx":087F
               Height          =   330
               Left            =   2610
               TabIndex        =   58
               Top             =   330
               Width           =   6075
               _ExtentX        =   10716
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
            Begin Threed.SSCommand CmdLimparIdentif 
               Height          =   330
               Left            =   5400
               TabIndex        =   59
               Top             =   1350
               Width           =   360
               _Version        =   65536
               _ExtentX        =   635
               _ExtentY        =   582
               _StockProps     =   78
               MouseIcon       =   "FrmNotasFiscais.frx":0894
               Picture         =   "FrmNotasFiscais.frx":0CE6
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
               Left            =   135
               TabIndex        =   62
               Top             =   390
               Width           =   1455
            End
            Begin VB.Label LblConta 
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
               Height          =   195
               Left            =   135
               TabIndex        =   61
               Top             =   900
               Width           =   1455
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
               Left            =   420
               TabIndex        =   60
               Top             =   1410
               Width           =   1155
            End
         End
         Begin VB.CommandButton CmdInsereDistribuicao 
            Caption         =   "Ins&erir"
            Height          =   285
            Left            =   -67140
            TabIndex        =   45
            Top             =   495
            Width           =   1080
         End
         Begin VB.CommandButton CmdRemoverDistribuicao 
            Caption         =   "Excl&uir"
            Height          =   285
            Left            =   -67140
            TabIndex        =   44
            Top             =   1185
            Width           =   1080
         End
         Begin VB.CommandButton CmdAlteraDistribuicao 
            Caption         =   "&Al&terar"
            Height          =   285
            Left            =   -67140
            TabIndex        =   43
            Top             =   840
            Width           =   1080
         End
         Begin TrueDBGrid70.TDBGrid TDBGrid3 
            Height          =   1890
            Left            =   -74805
            TabIndex        =   42
            Top             =   495
            Width           =   7530
            _ExtentX        =   13282
            _ExtentY        =   3334
            _LayoutType     =   4
            _RowHeight      =   12
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "CodPcr"
            Columns(0).DataField=   ""
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Centro Custo"
            Columns(1).DataField=   ""
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(2)._VlistStyle=   0
            Columns(2)._MaxComboItems=   5
            Columns(2).Caption=   "CodConta"
            Columns(2).DataField=   ""
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   0
            Columns(3)._MaxComboItems=   5
            Columns(3).Caption=   "Conta Contábil"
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
            Columns(5).Caption=   "Devolução"
            Columns(5).DataField=   ""
            Columns(5).NumberFormat=   "Standard"
            Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(6)._VlistStyle=   0
            Columns(6)._MaxComboItems=   5
            Columns(6).Caption=   "Valor Líquido"
            Columns(6).DataField=   ""
            Columns(6).NumberFormat=   "Standard"
            Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(7)._VlistStyle=   0
            Columns(7)._MaxComboItems=   5
            Columns(7).Caption=   "Percentual"
            Columns(7).DataField=   ""
            Columns(7).NumberFormat=   "Percent"
            Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(8)._VlistStyle=   0
            Columns(8)._MaxComboItems=   5
            Columns(8).Caption=   "CodIdentificador"
            Columns(8).DataField=   ""
            Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(9)._VlistStyle=   0
            Columns(9)._MaxComboItems=   5
            Columns(9).Caption=   "Identificador"
            Columns(9).DataField=   ""
            Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   10
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColMove=   -1  'True
            Splits(0).DividerColor=   12632256
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=10"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1048848"
            Splits(0)._ColumnProps(6)=   "Column(0).Visible=0"
            Splits(0)._ColumnProps(7)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(9)=   "Column(1).Width=2566"
            Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=2487"
            Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=1049104"
            Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
            Splits(0)._ColumnProps(15)=   "Column(1).AllowFocus=0"
            Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(17)=   "Column(1)._MinWidth=33"
            Splits(0)._ColumnProps(18)=   "Column(2).Width=2725"
            Splits(0)._ColumnProps(19)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(20)=   "Column(2)._WidthInPix=2646"
            Splits(0)._ColumnProps(21)=   "Column(2)._EditAlways=0"
            Splits(0)._ColumnProps(22)=   "Column(2)._ColStyle=1048848"
            Splits(0)._ColumnProps(23)=   "Column(2).Visible=0"
            Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
            Splits(0)._ColumnProps(25)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(26)=   "Column(2)._MinWidth=86574240"
            Splits(0)._ColumnProps(27)=   "Column(3).Width=2619"
            Splits(0)._ColumnProps(28)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(29)=   "Column(3)._WidthInPix=2540"
            Splits(0)._ColumnProps(30)=   "Column(3)._EditAlways=0"
            Splits(0)._ColumnProps(31)=   "Column(3)._ColStyle=1049104"
            Splits(0)._ColumnProps(32)=   "Column(3).WrapText=1"
            Splits(0)._ColumnProps(33)=   "Column(3).AllowFocus=0"
            Splits(0)._ColumnProps(34)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(35)=   "Column(3)._MinWidth=86574240"
            Splits(0)._ColumnProps(36)=   "Column(4).Width=2566"
            Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=2487"
            Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
            Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=1049106"
            Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
            Splits(0)._ColumnProps(42)=   "Column(4).AllowFocus=0"
            Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(44)=   "Column(4)._MinWidth=86573588"
            Splits(0)._ColumnProps(45)=   "Column(5).Width=2725"
            Splits(0)._ColumnProps(46)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(47)=   "Column(5)._WidthInPix=2646"
            Splits(0)._ColumnProps(48)=   "Column(5)._EditAlways=0"
            Splits(0)._ColumnProps(49)=   "Column(5)._ColStyle=1049362"
            Splits(0)._ColumnProps(50)=   "Column(5).Visible=0"
            Splits(0)._ColumnProps(51)=   "Column(5).WrapText=1"
            Splits(0)._ColumnProps(52)=   "Column(5).Order=6"
            Splits(0)._ColumnProps(53)=   "Column(6).Width=2725"
            Splits(0)._ColumnProps(54)=   "Column(6).DividerColor=0"
            Splits(0)._ColumnProps(55)=   "Column(6)._WidthInPix=2646"
            Splits(0)._ColumnProps(56)=   "Column(6)._EditAlways=0"
            Splits(0)._ColumnProps(57)=   "Column(6)._ColStyle=1049362"
            Splits(0)._ColumnProps(58)=   "Column(6).Visible=0"
            Splits(0)._ColumnProps(59)=   "Column(6).WrapText=1"
            Splits(0)._ColumnProps(60)=   "Column(6).Order=7"
            Splits(0)._ColumnProps(61)=   "Column(7).Width=1746"
            Splits(0)._ColumnProps(62)=   "Column(7).DividerColor=0"
            Splits(0)._ColumnProps(63)=   "Column(7)._WidthInPix=1667"
            Splits(0)._ColumnProps(64)=   "Column(7)._EditAlways=0"
            Splits(0)._ColumnProps(65)=   "Column(7)._ColStyle=1049106"
            Splits(0)._ColumnProps(66)=   "Column(7).WrapText=1"
            Splits(0)._ColumnProps(67)=   "Column(7).AllowFocus=0"
            Splits(0)._ColumnProps(68)=   "Column(7).Order=8"
            Splits(0)._ColumnProps(69)=   "Column(8).Width=2725"
            Splits(0)._ColumnProps(70)=   "Column(8).DividerColor=0"
            Splits(0)._ColumnProps(71)=   "Column(8)._WidthInPix=2646"
            Splits(0)._ColumnProps(72)=   "Column(8)._EditAlways=0"
            Splits(0)._ColumnProps(73)=   "Column(8).AllowSizing=0"
            Splits(0)._ColumnProps(74)=   "Column(8)._ColStyle=1049104"
            Splits(0)._ColumnProps(75)=   "Column(8).Visible=0"
            Splits(0)._ColumnProps(76)=   "Column(8).WrapText=1"
            Splits(0)._ColumnProps(77)=   "Column(8).Order=9"
            Splits(0)._ColumnProps(78)=   "Column(9).Width=2725"
            Splits(0)._ColumnProps(79)=   "Column(9).DividerColor=0"
            Splits(0)._ColumnProps(80)=   "Column(9)._WidthInPix=2646"
            Splits(0)._ColumnProps(81)=   "Column(9)._EditAlways=0"
            Splits(0)._ColumnProps(82)=   "Column(9)._ColStyle=1049104"
            Splits(0)._ColumnProps(83)=   "Column(9).WrapText=1"
            Splits(0)._ColumnProps(84)=   "Column(9).Order=10"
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
            DeadAreaBackColor=   -2147483633
            RowDividerColor =   12632256
            RowSubDividerColor=   12632256
            DirectionAfterEnter=   1
            MaxRows         =   250000
            _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
            _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
            _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
            _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
            _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=48,.bold=0,.fontsize=825,.italic=0"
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
            _StyleDefs(24)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
            _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
            _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
            _StyleDefs(27)  =   "Splits(0).FooterStyle:id=45,.parent=3"
            _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
            _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
            _StyleDefs(30)  =   "Splits(0).EditorStyle:id=47,.parent=7"
            _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
            _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
            _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
            _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
            _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
            _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=16,.parent=43"
            _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=13,.parent=44"
            _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=14,.parent=45"
            _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=15,.parent=47"
            _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=28,.parent=43,.alignment=0,.valignment=2"
            _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=44,.alignment=2"
            _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=45"
            _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=47"
            _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=20,.parent=43"
            _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=17,.parent=44"
            _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=18,.parent=45"
            _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=19,.parent=47"
            _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=32,.parent=43,.alignment=0,.valignment=2"
            _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=29,.parent=44,.alignment=2"
            _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=30,.parent=45"
            _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=31,.parent=47"
            _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=58,.parent=43,.alignment=1,.valignment=2"
            _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=55,.parent=44,.alignment=2"
            _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=56,.parent=45"
            _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=57,.parent=47"
            _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=66,.parent=43,.alignment=1"
            _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=63,.parent=44,.alignment=1"
            _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=64,.parent=45"
            _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=65,.parent=47"
            _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=24,.parent=43,.alignment=1"
            _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=21,.parent=44,.alignment=1"
            _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=22,.parent=45"
            _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=23,.parent=47"
            _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=62,.parent=43,.alignment=1,.valignment=2"
            _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=59,.parent=44,.alignment=2"
            _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=60,.parent=45"
            _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=61,.parent=47"
            _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=70,.parent=43"
            _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=67,.parent=44,.alignment=2"
            _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=68,.parent=45"
            _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=69,.parent=47"
            _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=74,.parent=43"
            _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=71,.parent=44,.alignment=2"
            _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=72,.parent=45"
            _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=73,.parent=47"
            _StyleDefs(76)  =   "Named:id=33:Normal"
            _StyleDefs(77)  =   ":id=33,.parent=0"
            _StyleDefs(78)  =   "Named:id=34:Heading"
            _StyleDefs(79)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(80)  =   ":id=34,.wraptext=-1"
            _StyleDefs(81)  =   "Named:id=35:Footing"
            _StyleDefs(82)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(83)  =   "Named:id=36:Selected"
            _StyleDefs(84)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(85)  =   "Named:id=37:Caption"
            _StyleDefs(86)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(87)  =   "Named:id=38:HighlightRow"
            _StyleDefs(88)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(89)  =   "Named:id=39:EvenRow"
            _StyleDefs(90)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(91)  =   "Named:id=40:OddRow"
            _StyleDefs(92)  =   ":id=40,.parent=33"
            _StyleDefs(93)  =   "Named:id=41:RecordSelector"
            _StyleDefs(94)  =   ":id=41,.parent=34"
            _StyleDefs(95)  =   "Named:id=42:FilterBar"
            _StyleDefs(96)  =   ":id=42,.parent=33"
         End
         Begin VB.Label LblValorNota 
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   -73440
            TabIndex        =   49
            Top             =   2430
            Width           =   1485
         End
         Begin VB.Label Label13 
            BackStyle       =   0  'Transparent
            Caption         =   "Valor da Nota:"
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
            Left            =   -74760
            TabIndex        =   48
            Top             =   2475
            Width           =   1290
         End
         Begin VB.Label LblValorTotalDistrib 
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   -68760
            TabIndex        =   47
            Top             =   2430
            Width           =   1485
         End
         Begin VB.Label Label11 
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Total:"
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
            Left            =   -69840
            TabIndex        =   46
            Top             =   2475
            Width           =   1095
         End
      End
      Begin VB.CommandButton CmdAlteraDesconto 
         Caption         =   "A&lterar"
         Height          =   330
         Left            =   -66920
         TabIndex        =   11
         Top             =   1370
         Width           =   1080
      End
      Begin VB.CommandButton CmdInsereduplicata 
         Caption         =   "&Inserir"
         Height          =   330
         Left            =   -74850
         TabIndex        =   7
         Top             =   4320
         Width           =   1080
      End
      Begin VB.CommandButton CmdAlteraduplicata 
         Caption         =   "&Alterar"
         Height          =   330
         Left            =   -73680
         TabIndex        =   8
         Top             =   4320
         Width           =   1080
      End
      Begin VB.CommandButton CmdExcluiduplicata 
         Caption         =   "&Excluir"
         Height          =   330
         Left            =   -72480
         TabIndex        =   9
         Top             =   4320
         Width           =   1080
      End
      Begin VB.CommandButton CmdExcluiDesconto 
         Caption         =   "E&xcluir"
         Height          =   330
         Left            =   -66920
         TabIndex        =   12
         Top             =   1770
         Width           =   1080
      End
      Begin VB.CommandButton CmdInsereDesconto 
         Caption         =   "I&nserir"
         Height          =   330
         Left            =   -66920
         TabIndex        =   10
         Top             =   960
         Width           =   1080
      End
      Begin Threed.SSPanel PanNotasFiscais 
         Height          =   1455
         Left            =   150
         TabIndex        =   16
         Top             =   960
         Width           =   9110
         _Version        =   65536
         _ExtentX        =   16069
         _ExtentY        =   2566
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.TextBox TxtValor 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            Height          =   315
            Left            =   7170
            TabIndex        =   4
            Top             =   510
            Width           =   1800
         End
         Begin VB.TextBox TxtDevolucao 
            Enabled         =   0   'False
            Height          =   315
            Left            =   7170
            TabIndex        =   37
            Text            =   "0"
            Top             =   510
            Width           =   1800
         End
         Begin VB.TextBox TxtSerie 
            Height          =   315
            Left            =   820
            MaxLength       =   3
            TabIndex        =   1
            Top             =   480
            Width           =   495
         End
         Begin MSDataListLib.DataCombo CboHistorico 
            Bindings        =   "FrmNotasFiscais.frx":0DF8
            Height          =   315
            Left            =   1080
            TabIndex        =   5
            Top             =   900
            Width           =   4095
            _ExtentX        =   7223
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            MatchEntry      =   -1  'True
            ListField       =   "hist_tx_descricao"
            BoundColumn     =   "hist_cd_codigo"
            Text            =   "CboHistorico"
         End
         Begin Threed.SSCommand CmdLimparHistorico 
            Height          =   330
            Left            =   5280
            TabIndex        =   26
            Top             =   900
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            Enabled         =   0   'False
            MouseIcon       =   "FrmNotasFiscais.frx":0E13
            Picture         =   "FrmNotasFiscais.frx":1265
         End
         Begin MSComCtl2.DTPicker DtpEntrada 
            Height          =   315
            Left            =   2760
            TabIndex        =   2
            Top             =   510
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            _Version        =   393216
            DateIsNull      =   -1  'True
            Format          =   81526785
            CurrentDate     =   37460
         End
         Begin MSComCtl2.DTPicker DtpEmissao 
            Height          =   315
            Left            =   5120
            TabIndex        =   3
            Top             =   510
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            _Version        =   393216
            DateIsNull      =   -1  'True
            Format          =   81526785
            CurrentDate     =   37460
         End
         Begin MSAdodcLib.Adodc Adodc1 
            Height          =   330
            Left            =   0
            Top             =   1320
            Visible         =   0   'False
            Width           =   1695
            _ExtentX        =   2990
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
            Bindings        =   "FrmNotasFiscais.frx":1377
            Height          =   330
            Left            =   840
            TabIndex        =   132
            Top             =   90
            Width           =   8145
            _ExtentX        =   14367
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "DESC_FORNCLIENTE"
            BoundColumn     =   "focl_cd_forncli"
            Text            =   "CboFornecedor"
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
         Begin VB.Label LblValor1 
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
            Left            =   6585
            TabIndex        =   19
            Top             =   540
            Width           =   555
         End
         Begin VB.Label LblDevolucao 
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
            Height          =   285
            Left            =   6600
            TabIndex        =   38
            Top             =   540
            Width           =   555
         End
         Begin VB.Label LblValorNota2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "Valor a Receber:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   210
            Left            =   5880
            TabIndex        =   24
            Top             =   945
            Width           =   1515
         End
         Begin VB.Label LblValorLiquido1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            Enabled         =   0   'False
            Height          =   315
            Left            =   7440
            TabIndex        =   6
            Top             =   900
            Width           =   1530
         End
         Begin VB.Label LblEntrada 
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
            Height          =   300
            Left            =   1460
            TabIndex        =   22
            Top             =   540
            Width           =   1185
         End
         Begin VB.Label LblEmissao 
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
            Height          =   285
            Left            =   4200
            TabIndex        =   21
            Top             =   540
            Width           =   885
         End
         Begin VB.Label LblSerie 
            Alignment       =   1  'Right Justify
            Caption         =   "Série:"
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
            Left            =   220
            TabIndex        =   20
            Top             =   495
            Width           =   555
         End
         Begin VB.Label LblHistorico 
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
            Height          =   315
            Left            =   70
            TabIndex        =   18
            Top             =   915
            Width           =   885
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
            Left            =   150
            TabIndex        =   17
            Top             =   135
            Width           =   645
         End
      End
      Begin TrueDBGrid70.TDBGrid TDBGrid1 
         Height          =   3135
         Left            =   -74880
         TabIndex        =   25
         Top             =   960
         Width           =   7815
         _ExtentX        =   13785
         _ExtentY        =   5530
         _LayoutType     =   4
         _RowHeight      =   12
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).ValueItems(0)._DefaultItem=   0
         Columns(0).ValueItems(0).Value=   ""
         Columns(0).ValueItems(0).Value.vt=   8
         Columns(0).ValueItems(0).DisplayValue=   ""
         Columns(0).ValueItems(0).DisplayValue.vt=   8
         Columns(0).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(0).ValueItems.Count=   1
         Columns(0).Caption=   "Descrição"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Vencimento"
         Columns(1).DataField=   ""
         Columns(1).NumberFormat=   "dd/mm/yy"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Valor"
         Columns(2).DataField=   ""
         Columns(2).NumberFormat=   "Standard"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "codigo"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Fatura"
         Columns(4).DataField=   ""
         Columns(4).NumberFormat=   "0.00%"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "Percentual"
         Columns(5).DataField=   ""
         Columns(5).NumberFormat=   "Percent"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Observação"
         Columns(6).DataField=   ""
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   7
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=7"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=6112"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=6033"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1057296"
         Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
         Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=88"
         Splits(0)._ColumnProps(10)=   "Column(1).Width=2619"
         Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=2540"
         Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=1049105"
         Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(16)=   "Column(1).AllowFocus=0"
         Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(18)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(19)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(20)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(21)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(22)=   "Column(2)._ColStyle=1049106"
         Splits(0)._ColumnProps(23)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(24)=   "Column(2).AllowFocus=0"
         Splits(0)._ColumnProps(25)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(26)=   "Column(2)._MinWidth=87777292"
         Splits(0)._ColumnProps(27)=   "Column(3).Width=2064"
         Splits(0)._ColumnProps(28)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(29)=   "Column(3)._WidthInPix=1984"
         Splits(0)._ColumnProps(30)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(31)=   "Column(3)._ColStyle=1049104"
         Splits(0)._ColumnProps(32)=   "Column(3).Visible=0"
         Splits(0)._ColumnProps(33)=   "Column(3).WrapText=1"
         Splits(0)._ColumnProps(34)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(35)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(36)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(37)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(38)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(39)=   "Column(4)._ColStyle=1049104"
         Splits(0)._ColumnProps(40)=   "Column(4).Visible=0"
         Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
         Splits(0)._ColumnProps(42)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(43)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(44)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(45)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(46)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(47)=   "Column(5)._ColStyle=2097682"
         Splits(0)._ColumnProps(48)=   "Column(5).WrapText=1"
         Splits(0)._ColumnProps(49)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(50)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(51)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(52)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(53)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(54)=   "Column(6)._ColStyle=1049104"
         Splits(0)._ColumnProps(55)=   "Column(6).WrapText=1"
         Splits(0)._ColumnProps(56)=   "Column(6).Order=7"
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
         DeadAreaBackColor=   -2147483633
         RowDividerColor =   12632256
         RowSubDividerColor=   12632256
         DirectionAfterEnter=   1
         MaxRows         =   250000
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=192,.bold=0,.fontsize=825,.italic=0"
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
         _StyleDefs(24)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
         _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
         _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2,.alignment=2"
         _StyleDefs(27)  =   "Splits(0).FooterStyle:id=45,.parent=3"
         _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
         _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
         _StyleDefs(30)  =   "Splits(0).EditorStyle:id=47,.parent=7"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
         _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
         _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(37)  =   ":id=28,.locked=-1"
         _StyleDefs(38)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=44,.alignment=2"
         _StyleDefs(39)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=45"
         _StyleDefs(40)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=47"
         _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=32,.parent=43,.alignment=2,.valignment=2"
         _StyleDefs(42)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=44,.alignment=2"
         _StyleDefs(43)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=45"
         _StyleDefs(44)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=47"
         _StyleDefs(45)  =   "Splits(0).Columns(2).Style:id=58,.parent=43,.alignment=1,.valignment=2"
         _StyleDefs(46)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=44,.alignment=2"
         _StyleDefs(47)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=45"
         _StyleDefs(48)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=47"
         _StyleDefs(49)  =   "Splits(0).Columns(3).Style:id=62,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(50)  =   "Splits(0).Columns(3).HeadingStyle:id=59,.parent=44"
         _StyleDefs(51)  =   "Splits(0).Columns(3).FooterStyle:id=60,.parent=45"
         _StyleDefs(52)  =   "Splits(0).Columns(3).EditorStyle:id=61,.parent=47"
         _StyleDefs(53)  =   "Splits(0).Columns(4).Style:id=66,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(54)  =   "Splits(0).Columns(4).HeadingStyle:id=63,.parent=44"
         _StyleDefs(55)  =   "Splits(0).Columns(4).FooterStyle:id=64,.parent=45"
         _StyleDefs(56)  =   "Splits(0).Columns(4).EditorStyle:id=65,.parent=47"
         _StyleDefs(57)  =   "Splits(0).Columns(5).Style:id=16,.parent=43,.alignment=1"
         _StyleDefs(58)  =   "Splits(0).Columns(5).HeadingStyle:id=13,.parent=44"
         _StyleDefs(59)  =   "Splits(0).Columns(5).FooterStyle:id=14,.parent=45,.alignment=2"
         _StyleDefs(60)  =   "Splits(0).Columns(5).EditorStyle:id=15,.parent=47"
         _StyleDefs(61)  =   "Splits(0).Columns(6).Style:id=20,.parent=43"
         _StyleDefs(62)  =   "Splits(0).Columns(6).HeadingStyle:id=17,.parent=44"
         _StyleDefs(63)  =   "Splits(0).Columns(6).FooterStyle:id=18,.parent=45"
         _StyleDefs(64)  =   "Splits(0).Columns(6).EditorStyle:id=19,.parent=47"
         _StyleDefs(65)  =   "Named:id=33:Normal"
         _StyleDefs(66)  =   ":id=33,.parent=0"
         _StyleDefs(67)  =   "Named:id=34:Heading"
         _StyleDefs(68)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(69)  =   ":id=34,.wraptext=-1"
         _StyleDefs(70)  =   "Named:id=35:Footing"
         _StyleDefs(71)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(72)  =   "Named:id=36:Selected"
         _StyleDefs(73)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(74)  =   "Named:id=37:Caption"
         _StyleDefs(75)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(76)  =   "Named:id=38:HighlightRow"
         _StyleDefs(77)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(78)  =   "Named:id=39:EvenRow"
         _StyleDefs(79)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(80)  =   "Named:id=40:OddRow"
         _StyleDefs(81)  =   ":id=40,.parent=33"
         _StyleDefs(82)  =   "Named:id=41:RecordSelector"
         _StyleDefs(83)  =   ":id=41,.parent=34"
         _StyleDefs(84)  =   "Named:id=42:FilterBar"
         _StyleDefs(85)  =   ":id=42,.parent=33"
      End
      Begin TrueDBGrid70.TDBGrid TDBGrid2 
         Height          =   3255
         Left            =   -74850
         TabIndex        =   27
         Top             =   960
         Width           =   8985
         _ExtentX        =   15849
         _ExtentY        =   5741
         _LayoutType     =   4
         _RowHeight      =   27
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Código"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Vencimento"
         Columns(1).DataField=   ""
         Columns(1).NumberFormat=   "dd/mm/yy"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Valor"
         Columns(2).DataField=   ""
         Columns(2).NumberFormat=   "Standard"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Devolução"
         Columns(3).DataField=   ""
         Columns(3).NumberFormat=   "Standard"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Valor Líquido"
         Columns(4).DataField=   ""
         Columns(4).NumberFormat=   "Standard"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).Caption=   "CodStatus"
         Columns(5).DataField=   ""
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Status"
         Columns(6).DataField=   ""
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).Caption=   "CodTipoPagto"
         Columns(7).DataField=   ""
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "Tipo Pag."
         Columns(8).DataField=   ""
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "Doc. Pag."
         Columns(9).DataField=   ""
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "Data Pag."
         Columns(10).DataField=   ""
         Columns(10).NumberFormat=   "dd/mm/yy"
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "CodConta"
         Columns(11).DataField=   ""
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "Conta Corrente (Empresa)"
         Columns(12).DataField=   ""
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(13)._VlistStyle=   0
         Columns(13)._MaxComboItems=   5
         Columns(13).Caption=   "Cód. Duplicata"
         Columns(13).DataField=   ""
         Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   14
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColMove=   -1  'True
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=14"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=1058"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=979"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1057296"
         Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
         Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(9)=   "Column(1).Width=1693"
         Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=1614"
         Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=1057297"
         Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(15)=   "Column(1).AllowFocus=0"
         Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(17)=   "Column(2).Width=2275"
         Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=2196"
         Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(21)=   "Column(2)._ColStyle=1057554"
         Splits(0)._ColumnProps(22)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(23)=   "Column(2).AllowFocus=0"
         Splits(0)._ColumnProps(24)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(25)=   "Column(2)._MinWidth=1953261894"
         Splits(0)._ColumnProps(26)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(27)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(28)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(29)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(30)=   "Column(3)._ColStyle=1057554"
         Splits(0)._ColumnProps(31)=   "Column(3).Visible=0"
         Splits(0)._ColumnProps(32)=   "Column(3).WrapText=1"
         Splits(0)._ColumnProps(33)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(34)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(35)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(36)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(37)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(38)=   "Column(4)._ColStyle=1057554"
         Splits(0)._ColumnProps(39)=   "Column(4).Visible=0"
         Splits(0)._ColumnProps(40)=   "Column(4).WrapText=1"
         Splits(0)._ColumnProps(41)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(42)=   "Column(5).Width=2064"
         Splits(0)._ColumnProps(43)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(44)=   "Column(5)._WidthInPix=1984"
         Splits(0)._ColumnProps(45)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(46)=   "Column(5)._ColStyle=1049362"
         Splits(0)._ColumnProps(47)=   "Column(5).Visible=0"
         Splits(0)._ColumnProps(48)=   "Column(5).WrapText=1"
         Splits(0)._ColumnProps(49)=   "Column(5).AllowFocus=0"
         Splits(0)._ColumnProps(50)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(51)=   "Column(6).Width=2143"
         Splits(0)._ColumnProps(52)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(53)=   "Column(6)._WidthInPix=2064"
         Splits(0)._ColumnProps(54)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(55)=   "Column(6)._ColStyle=1057296"
         Splits(0)._ColumnProps(56)=   "Column(6).WrapText=1"
         Splits(0)._ColumnProps(57)=   "Column(6).AllowFocus=0"
         Splits(0)._ColumnProps(58)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(59)=   "Column(7).Width=2725"
         Splits(0)._ColumnProps(60)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(61)=   "Column(7)._WidthInPix=2646"
         Splits(0)._ColumnProps(62)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(63)=   "Column(7)._ColStyle=1048848"
         Splits(0)._ColumnProps(64)=   "Column(7).Visible=0"
         Splits(0)._ColumnProps(65)=   "Column(7).WrapText=1"
         Splits(0)._ColumnProps(66)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(67)=   "Column(8).Width=1984"
         Splits(0)._ColumnProps(68)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(69)=   "Column(8)._WidthInPix=1905"
         Splits(0)._ColumnProps(70)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(71)=   "Column(8)._ColStyle=1057296"
         Splits(0)._ColumnProps(72)=   "Column(8).WrapText=1"
         Splits(0)._ColumnProps(73)=   "Column(8).AllowFocus=0"
         Splits(0)._ColumnProps(74)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(75)=   "Column(9).Width=1720"
         Splits(0)._ColumnProps(76)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(77)=   "Column(9)._WidthInPix=1640"
         Splits(0)._ColumnProps(78)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(79)=   "Column(9)._ColStyle=1057296"
         Splits(0)._ColumnProps(80)=   "Column(9).WrapText=1"
         Splits(0)._ColumnProps(81)=   "Column(9).AllowFocus=0"
         Splits(0)._ColumnProps(82)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(83)=   "Column(10).Width=1535"
         Splits(0)._ColumnProps(84)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(85)=   "Column(10)._WidthInPix=1455"
         Splits(0)._ColumnProps(86)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(87)=   "Column(10)._ColStyle=1057297"
         Splits(0)._ColumnProps(88)=   "Column(10).WrapText=1"
         Splits(0)._ColumnProps(89)=   "Column(10).AllowFocus=0"
         Splits(0)._ColumnProps(90)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(91)=   "Column(11).Width=2725"
         Splits(0)._ColumnProps(92)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(93)=   "Column(11)._WidthInPix=2646"
         Splits(0)._ColumnProps(94)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(95)=   "Column(11)._ColStyle=1048848"
         Splits(0)._ColumnProps(96)=   "Column(11).Visible=0"
         Splits(0)._ColumnProps(97)=   "Column(11).WrapText=1"
         Splits(0)._ColumnProps(98)=   "Column(11).Order=12"
         Splits(0)._ColumnProps(99)=   "Column(12).Width=3863"
         Splits(0)._ColumnProps(100)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(101)=   "Column(12)._WidthInPix=3784"
         Splits(0)._ColumnProps(102)=   "Column(12)._EditAlways=0"
         Splits(0)._ColumnProps(103)=   "Column(12)._ColStyle=1057296"
         Splits(0)._ColumnProps(104)=   "Column(12).WrapText=1"
         Splits(0)._ColumnProps(105)=   "Column(12).AllowFocus=0"
         Splits(0)._ColumnProps(106)=   "Column(12).Order=13"
         Splits(0)._ColumnProps(107)=   "Column(13).Width=2725"
         Splits(0)._ColumnProps(108)=   "Column(13).DividerColor=0"
         Splits(0)._ColumnProps(109)=   "Column(13)._WidthInPix=2646"
         Splits(0)._ColumnProps(110)=   "Column(13)._EditAlways=0"
         Splits(0)._ColumnProps(111)=   "Column(13)._ColStyle=1048848"
         Splits(0)._ColumnProps(112)=   "Column(13).Visible=0"
         Splits(0)._ColumnProps(113)=   "Column(13).WrapText=1"
         Splits(0)._ColumnProps(114)=   "Column(13).Order=14"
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
         HeadLines       =   1,5
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   -2147483633
         RowDividerColor =   12632256
         RowSubDividerColor=   12632256
         DirectionAfterEnter=   1
         MaxRows         =   250000
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=196,.bold=0,.fontsize=825,.italic=0"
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
         _StyleDefs(24)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
         _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
         _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
         _StyleDefs(27)  =   "Splits(0).FooterStyle:id=45,.parent=3"
         _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
         _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
         _StyleDefs(30)  =   "Splits(0).EditorStyle:id=47,.parent=7"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
         _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
         _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(37)  =   ":id=28,.locked=-1"
         _StyleDefs(38)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=44,.alignment=2"
         _StyleDefs(39)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=45"
         _StyleDefs(40)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=47"
         _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=32,.parent=43,.alignment=2,.valignment=2"
         _StyleDefs(42)  =   ":id=32,.locked=-1"
         _StyleDefs(43)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=44,.alignment=2"
         _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=45"
         _StyleDefs(45)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=47"
         _StyleDefs(46)  =   "Splits(0).Columns(2).Style:id=58,.parent=43,.alignment=1,.valignment=2"
         _StyleDefs(47)  =   ":id=58,.locked=-1"
         _StyleDefs(48)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=44,.alignment=1"
         _StyleDefs(49)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=45"
         _StyleDefs(50)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=47"
         _StyleDefs(51)  =   "Splits(0).Columns(3).Style:id=20,.parent=43,.alignment=1,.locked=-1"
         _StyleDefs(52)  =   "Splits(0).Columns(3).HeadingStyle:id=17,.parent=44,.alignment=1"
         _StyleDefs(53)  =   "Splits(0).Columns(3).FooterStyle:id=18,.parent=45"
         _StyleDefs(54)  =   "Splits(0).Columns(3).EditorStyle:id=19,.parent=47"
         _StyleDefs(55)  =   "Splits(0).Columns(4).Style:id=16,.parent=43,.alignment=1,.locked=-1"
         _StyleDefs(56)  =   "Splits(0).Columns(4).HeadingStyle:id=13,.parent=44,.alignment=1"
         _StyleDefs(57)  =   "Splits(0).Columns(4).FooterStyle:id=14,.parent=45"
         _StyleDefs(58)  =   "Splits(0).Columns(4).EditorStyle:id=15,.parent=47"
         _StyleDefs(59)  =   "Splits(0).Columns(5).Style:id=62,.parent=43,.alignment=1,.valignment=2"
         _StyleDefs(60)  =   "Splits(0).Columns(5).HeadingStyle:id=59,.parent=44,.alignment=1,.locked=0"
         _StyleDefs(61)  =   "Splits(0).Columns(5).FooterStyle:id=60,.parent=45"
         _StyleDefs(62)  =   "Splits(0).Columns(5).EditorStyle:id=61,.parent=47,.locked=0"
         _StyleDefs(63)  =   "Splits(0).Columns(6).Style:id=66,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(64)  =   ":id=66,.locked=-1"
         _StyleDefs(65)  =   "Splits(0).Columns(6).HeadingStyle:id=63,.parent=44,.alignment=2"
         _StyleDefs(66)  =   "Splits(0).Columns(6).FooterStyle:id=64,.parent=45"
         _StyleDefs(67)  =   "Splits(0).Columns(6).EditorStyle:id=65,.parent=47"
         _StyleDefs(68)  =   "Splits(0).Columns(7).Style:id=70,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(69)  =   "Splits(0).Columns(7).HeadingStyle:id=67,.parent=44"
         _StyleDefs(70)  =   "Splits(0).Columns(7).FooterStyle:id=68,.parent=45"
         _StyleDefs(71)  =   "Splits(0).Columns(7).EditorStyle:id=69,.parent=47"
         _StyleDefs(72)  =   "Splits(0).Columns(8).Style:id=74,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(73)  =   ":id=74,.locked=-1"
         _StyleDefs(74)  =   "Splits(0).Columns(8).HeadingStyle:id=71,.parent=44,.alignment=2"
         _StyleDefs(75)  =   "Splits(0).Columns(8).FooterStyle:id=72,.parent=45"
         _StyleDefs(76)  =   "Splits(0).Columns(8).EditorStyle:id=73,.parent=47"
         _StyleDefs(77)  =   "Splits(0).Columns(9).Style:id=78,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(78)  =   ":id=78,.locked=-1"
         _StyleDefs(79)  =   "Splits(0).Columns(9).HeadingStyle:id=75,.parent=44,.alignment=2"
         _StyleDefs(80)  =   "Splits(0).Columns(9).FooterStyle:id=76,.parent=45"
         _StyleDefs(81)  =   "Splits(0).Columns(9).EditorStyle:id=77,.parent=47"
         _StyleDefs(82)  =   "Splits(0).Columns(10).Style:id=82,.parent=43,.alignment=2,.valignment=2"
         _StyleDefs(83)  =   ":id=82,.locked=-1"
         _StyleDefs(84)  =   "Splits(0).Columns(10).HeadingStyle:id=79,.parent=44,.alignment=2"
         _StyleDefs(85)  =   "Splits(0).Columns(10).FooterStyle:id=80,.parent=45"
         _StyleDefs(86)  =   "Splits(0).Columns(10).EditorStyle:id=81,.parent=47"
         _StyleDefs(87)  =   "Splits(0).Columns(11).Style:id=86,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(88)  =   "Splits(0).Columns(11).HeadingStyle:id=83,.parent=44"
         _StyleDefs(89)  =   "Splits(0).Columns(11).FooterStyle:id=84,.parent=45"
         _StyleDefs(90)  =   "Splits(0).Columns(11).EditorStyle:id=85,.parent=47"
         _StyleDefs(91)  =   "Splits(0).Columns(12).Style:id=90,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(92)  =   ":id=90,.locked=-1"
         _StyleDefs(93)  =   "Splits(0).Columns(12).HeadingStyle:id=87,.parent=44,.alignment=2"
         _StyleDefs(94)  =   "Splits(0).Columns(12).FooterStyle:id=88,.parent=45"
         _StyleDefs(95)  =   "Splits(0).Columns(12).EditorStyle:id=89,.parent=47"
         _StyleDefs(96)  =   "Splits(0).Columns(13).Style:id=102,.parent=43,.alignment=0,.valignment=2"
         _StyleDefs(97)  =   "Splits(0).Columns(13).HeadingStyle:id=99,.parent=44"
         _StyleDefs(98)  =   "Splits(0).Columns(13).FooterStyle:id=100,.parent=45"
         _StyleDefs(99)  =   "Splits(0).Columns(13).EditorStyle:id=101,.parent=47"
         _StyleDefs(100) =   "Named:id=33:Normal"
         _StyleDefs(101) =   ":id=33,.parent=0"
         _StyleDefs(102) =   "Named:id=34:Heading"
         _StyleDefs(103) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(104) =   ":id=34,.wraptext=-1"
         _StyleDefs(105) =   "Named:id=35:Footing"
         _StyleDefs(106) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(107) =   "Named:id=36:Selected"
         _StyleDefs(108) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(109) =   "Named:id=37:Caption"
         _StyleDefs(110) =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(111) =   "Named:id=38:HighlightRow"
         _StyleDefs(112) =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(113) =   "Named:id=39:EvenRow"
         _StyleDefs(114) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(115) =   "Named:id=40:OddRow"
         _StyleDefs(116) =   ":id=40,.parent=33"
         _StyleDefs(117) =   "Named:id=41:RecordSelector"
         _StyleDefs(118) =   ":id=41,.parent=34"
         _StyleDefs(119) =   "Named:id=42:FilterBar"
         _StyleDefs(120) =   ":id=42,.parent=33"
      End
      Begin Threed.SSPanel PnlDados1 
         Height          =   360
         Left            =   -74850
         TabIndex        =   30
         Top             =   480
         Width           =   6705
         _Version        =   65536
         _ExtentX        =   11827
         _ExtentY        =   635
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   1
      End
      Begin Threed.SSPanel PnlDados1_1 
         Height          =   360
         Left            =   -68100
         TabIndex        =   31
         Top             =   450
         Width           =   2280
         _Version        =   65536
         _ExtentX        =   4022
         _ExtentY        =   635
         _StockProps     =   15
         ForeColor       =   8388608
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSPanel PnlDados2 
         Height          =   360
         Left            =   -74850
         TabIndex        =   32
         Top             =   450
         Width           =   6705
         _Version        =   65536
         _ExtentX        =   11827
         _ExtentY        =   635
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   1
      End
      Begin Threed.SSPanel PnlDados2_2 
         Height          =   360
         Left            =   -68100
         TabIndex        =   33
         Top             =   450
         Width           =   2280
         _Version        =   65536
         _ExtentX        =   4022
         _ExtentY        =   635
         _StockProps     =   15
         ForeColor       =   8388608
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSPanel PnlDados3 
         Height          =   360
         Left            =   -74850
         TabIndex        =   34
         Top             =   450
         Width           =   6705
         _Version        =   65536
         _ExtentX        =   11827
         _ExtentY        =   635
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   1
      End
      Begin Threed.SSPanel PnlDados3_3 
         Height          =   360
         Left            =   -68100
         TabIndex        =   35
         Top             =   450
         Width           =   2280
         _Version        =   65536
         _ExtentX        =   4022
         _ExtentY        =   635
         _StockProps     =   15
         ForeColor       =   8388608
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSPanel PanStatus 
         Height          =   555
         Left            =   150
         TabIndex        =   39
         Top             =   450
         Width           =   3915
         _Version        =   65536
         _ExtentX        =   6906
         _ExtentY        =   979
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelInner      =   2
         Begin VB.ComboBox CboStatus 
            Height          =   315
            ItemData        =   "FrmNotasFiscais.frx":1393
            Left            =   960
            List            =   "FrmNotasFiscais.frx":139D
            Style           =   2  'Dropdown List
            TabIndex        =   0
            Top             =   120
            Width           =   2775
         End
         Begin VB.Label LblStatus1 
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
            Height          =   195
            Left            =   150
            TabIndex        =   40
            Top             =   165
            Width           =   645
         End
      End
      Begin Threed.SSPanel PanNumDoc 
         Height          =   450
         Left            =   6990
         TabIndex        =   63
         Top             =   450
         Visible         =   0   'False
         Width           =   2265
         _Version        =   65536
         _ExtentX        =   3995
         _ExtentY        =   794
         _StockProps     =   15
         Caption         =   "Nº Doc.:"
         ForeColor       =   8388608
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelInner      =   2
      End
      Begin Threed.SSPanel SSPanel1 
         Height          =   495
         Index           =   0
         Left            =   4065
         TabIndex        =   64
         Top             =   450
         Width           =   2895
         _Version        =   65536
         _ExtentX        =   5106
         _ExtentY        =   873
         _StockProps     =   15
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         BevelInner      =   1
         Begin VB.TextBox TxtDocSubstituido 
            Height          =   315
            Left            =   1485
            MaxLength       =   14
            TabIndex        =   66
            Top             =   90
            Width           =   1275
         End
         Begin VB.Label LblNFSubstituta 
            Alignment       =   1  'Right Justify
            Caption         =   "Substitui NF Nº:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   195
            Left            =   60
            TabIndex        =   65
            Top             =   150
            Width           =   1410
         End
      End
      Begin MSDataListLib.DataCombo CboContrato 
         Bindings        =   "FrmNotasFiscais.frx":13BB
         Height          =   330
         Left            =   -73905
         TabIndex        =   130
         Top             =   900
         Width           =   8085
         _ExtentX        =   14261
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
      Begin Threed.SSPanel TxtArquivoBM 
         DataField       =   "Logomarca"
         DataSource      =   "DataPadroes"
         Height          =   375
         Left            =   -74850
         TabIndex        =   134
         Top             =   1200
         Width           =   6150
         _Version        =   65536
         _ExtentX        =   10848
         _ExtentY        =   661
         _StockProps     =   15
         BackColor       =   12632256
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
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
      Begin Threed.SSPanel txtArquivoNF 
         DataField       =   "Logomarca"
         DataSource      =   "DataPadroes"
         Height          =   375
         Left            =   -74850
         TabIndex        =   137
         Top             =   2640
         Width           =   6150
         _Version        =   65536
         _ExtentX        =   10848
         _ExtentY        =   661
         _StockProps     =   15
         BackColor       =   12632256
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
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
      Begin Threed.SSPanel TxtArquivoRM 
         DataField       =   "Logomarca"
         DataSource      =   "DataPadroes"
         Height          =   375
         Left            =   -74850
         TabIndex        =   144
         Top             =   1920
         Width           =   6150
         _Version        =   65536
         _ExtentX        =   10848
         _ExtentY        =   661
         _StockProps     =   15
         BackColor       =   12632256
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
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
      Begin Threed.SSPanel txtArquivoCRINSS 
         DataField       =   "Logomarca"
         DataSource      =   "DataPadroes"
         Height          =   375
         Left            =   -74880
         TabIndex        =   158
         Top             =   4080
         Width           =   6150
         _Version        =   65536
         _ExtentX        =   10848
         _ExtentY        =   661
         _StockProps     =   15
         BackColor       =   12632256
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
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
      Begin VB.Label Label5 
         Caption         =   "Comprovante de Retenções INSS:"
         Height          =   255
         Left            =   -74880
         TabIndex        =   161
         Top             =   3840
         Width           =   2895
      End
      Begin VB.Label Label4 
         Caption         =   "Comprovante de Retenções ISS:"
         Height          =   255
         Left            =   -74880
         TabIndex        =   153
         Top             =   3120
         Width           =   2895
      End
      Begin VB.Label Label2 
         Caption         =   "RM:"
         Height          =   195
         Left            =   -74850
         TabIndex        =   143
         Top             =   1680
         Width           =   1980
      End
      Begin VB.Label Label1 
         Caption         =   "Nota Fiscal:"
         Height          =   195
         Left            =   -74850
         TabIndex        =   138
         Top             =   2400
         Width           =   1980
      End
      Begin VB.Label LblNomeArquivo 
         Caption         =   "Boletim de Medição:"
         Height          =   195
         Left            =   -74850
         TabIndex        =   135
         Top             =   960
         Width           =   1980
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
         ForeColor       =   &H00000080&
         Height          =   180
         Left            =   -74850
         TabIndex        =   131
         Top             =   960
         Width           =   825
      End
      Begin VB.Label LblValorTotal 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   -67320
         TabIndex        =   29
         Top             =   4350
         Width           =   1485
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Total:"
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
         Left            =   -68520
         TabIndex        =   28
         Top             =   4395
         Width           =   1170
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Total:"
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
         Left            =   -70200
         TabIndex        =   23
         Top             =   4395
         Width           =   1050
      End
   End
End
Attribute VB_Name = "FrmNotasFiscais"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MAX_PATH = 260
Private Const BLOCK_SIZE = 10000

Dim XLF_VALORTOTALDUPLICATA As Double 'Acumula o total de duplicatas até compor o valor total da Nota Fiscal
Dim XLF_VALORTOTALDISTRIBUICAO As Double 'Acumula o total de distribuições até compor o valor total da Nota Fiscal
Dim XLF_VALORTOTALITENS As Double 'Acumula o total de distribuições até compor o valor total da Nota Fiscal
Dim Xtipomov As String
Dim Xdebcred As String
Dim Xbancoforn As Integer
Dim XConta As Integer
Dim xcont As Integer 'Controle na ditribuicao
Dim XContDesc As Integer 'Controle em descontos
Dim XDistribuido As String 'verifica se o valor total foi distribuido
Dim XPcr As String  'Armazena o pcr digitado na distribuicao
Dim xcc As String   'Armazena a conta contábil digitada na distribuicao
Dim xcod As String 'Armazena o desconto escolhido na alteracao do desconto
Dim xNumFat As Long
Dim Tipo As String 'Verifica o tipo do documento
Dim XTipoFatura As String '1=(1 nota 1 dupl) 2=(1 nota 1 ou + dupl) 3=(2 ou + notas p/ 1 ou + dupl)
Dim XValorBruto As Double  'Armazena o valor bruto da nota
Dim Status As String 'Armazena o Status da Nota Fiscal
Dim XVlDuplicata As Double 'Valor inicial da duplicata que está sendo alterada
Dim NumDocAnt As String 'armazena o nº do documento no caso de uma alteração
Dim XFB_PROVISIONA As Boolean   'Indica se a NF deve ou não ser provisionada

'Variáveis para viabilizar utilização dos grids unbound
Dim Vetor1 As New XArray
Dim Vetor2 As New XArray
Dim Vetor3 As New XArray
Dim Vetor4 As New XArray 'Descontos/Acrescimos de duplicata
Dim Vetor5 As New XArray 'Itens de uma Nota Fiscal
Dim VetAnt As New XArray 'Armazena os valores do vetor antes das alterações
Dim EntrouDesc As Boolean 'Controla a entrada na orelha de desconto
Dim EntrouDupl As Boolean 'Controla a entrada na orelha de duplicata
Dim EntrouDist As Boolean 'Controla a entrada na orelha de distribuicao
Dim XDistribuicao As String 'Armazena o tipo de operação (A:alteração, I: inserção)do grid que será executada
Dim XDuplicata As String 'Armazena o tipo de operação (A:alteração, I: inserção)do grid que será executada
Dim XDesconto As String 'Armazena o tipo de operação (A:alteração, I: inserção)do grid que será executada
Dim XLT_ITENS As String 'Armazena o tipo de operação (A:alteração, I: inserção)do grid que será executada
Dim XFT_INSPARCMULTIPLA As String
Dim XFT_INSDUPLMULTIPLA As String
Dim XFT_NOTADUPLICATA As String ' Informar se é Nota ou Duplicata
Dim XFL_TIPODOC As Long         'Obter o código do documento cuja sigla é NFFS
Dim ImportacaoXml As Boolean
Dim p As Integer

' Variaveis para obter apenas nome do arquivo
Dim sFilenamewithpath As String
Dim sFilename As String


'Variável utilizada na alteração da duplicata
Dim PosCursor As Integer 'Guarda o Bookmark do grid

Dim errLoop As ADODB.Error
Dim StrError As String

Private Type SHITEMID
    cb As Long
    abID As Byte
End Type

Private Type ITEMIDLIST
    mkid As SHITEMID
End Type

Private Const CSIDL_PERSONAL As Long = &H5
Private Declare Function SHGetSpecialFolderLocation Lib "shell32.dll" _
                        (ByVal hwndOwner As Long, ByVal nFolder As Long, _
                         pidl As ITEMIDLIST) As Long
Private Declare Function SHGetPathFromIDList Lib "shell32.dll" Alias "SHGetPathFromIDListA" _
                        (ByVal pidl As Long, ByVal pszPath As String) As Long

Private Declare Function ShellExecute Lib "shell32.dll" Alias _
      "ShellExecuteA" (ByVal hwnd As Long, ByVal lpszOp As _
      String, ByVal lpszFile As String, ByVal lpszParams As String, _
      ByVal lpszDir As String, ByVal FsShowCmd As Long) As Long

Private Declare Function GetDesktopWindow Lib "user32" () As Long

Const SW_SHOWNORMAL = 1

Const SE_ERR_FNF = 2&
Const SE_ERR_PNF = 3&
Const SE_ERR_ACCESSDENIED = 5&
Const SE_ERR_OOM = 8&
Const SE_ERR_DLLNOTFOUND = 32&
Const SE_ERR_SHARE = 26&
Const SE_ERR_ASSOCINCOMPLETE = 27&
Const SE_ERR_DDETIMEOUT = 28&
Const SE_ERR_DDEFAIL = 29&
Const SE_ERR_DDEBUSY = 30&
Const SE_ERR_NOASSOC = 31&
Const ERROR_BAD_FORMAT = 11&
        
Dim XFV_VETORLOG() As Variant
Dim XFT_LOG As String
Dim XFT_CONTADORLOG As Integer
Dim XFM_MATRIZNOTAFISCAL As Variant
Dim XFM_MATRIZPAGAMENTO As Variant
Dim XFM_MATRIZAPROPRIACAO As Variant

Private Sub AbreArquivo(arquivo As String)

Dim r As Long, msg As String
        
    r = StartDoc(arquivo)
    If r <= 32 Then
        'There was an error
        Select Case r
            Case SE_ERR_FNF
                msg = "File not found"
            Case SE_ERR_PNF
                msg = "Path not found"
            Case SE_ERR_ACCESSDENIED
                msg = "Access denied"
            Case SE_ERR_OOM
                msg = "Out of memory"
            Case SE_ERR_DLLNOTFOUND
                msg = "DLL not found"
            Case SE_ERR_SHARE
                msg = "A sharing violation occurred"
            Case SE_ERR_ASSOCINCOMPLETE
                msg = "Incomplete or invalid file association"
            Case SE_ERR_DDETIMEOUT
                msg = "DDE Time out"
            Case SE_ERR_DDEFAIL
                msg = "DDE transaction failed"
            Case SE_ERR_DDEBUSY
                msg = "DDE busy"
            Case SE_ERR_NOASSOC
                msg = "No association for file extension"
            Case ERROR_BAD_FORMAT
                msg = "Invalid EXE file or error in EXE image"
            Case Else
                msg = "Unknown error"
        End Select
        MsgBox msg
    End If
End Sub
     
Function StartDoc(DocName As String) As Long
    Dim Scr_hDC As Long
    Scr_hDC = GetDesktopWindow()
    StartDoc = ShellExecute(Scr_hDC, "Open", DocName, _
    "", "C:\", SW_SHOWNORMAL)
End Function
      
Public Function Rep_Documents() As String
    Dim lRet As Long, IDL As ITEMIDLIST, sPath As String
    lRet = SHGetSpecialFolderLocation(100&, CSIDL_PERSONAL, IDL)
    If lRet = 0 Then
        sPath = String$(512, Chr$(0))
        lRet = SHGetPathFromIDList(ByVal IDL.mkid.cb, ByVal sPath)
        Rep_Documents = Left$(sPath, InStr(sPath, Chr$(0)) - 1)
    Else
        Rep_Documents = vbNullString
    End If
End Function

Function ConsistenciaStatus() As Boolean
    Dim ExisteStatus As Boolean
    Dim x As Byte
    
    If EntrouDupl Or XInserir = "A" Then
        If Vetor2(0, 0) <> Empty Then
            ExisteStatus = False
            If CboStatus.ListIndex = 0 Then
                'Se o status for Compromissado, pelo menos 1 parcela deve ser compromissada
                While x <= Vetor2.UpperBound(1)
                    If Vetor2(x, 5) = "C" Then
                        ExisteStatus = True
                        x = Vetor2.UpperBound(1) + 1
                    ElseIf Vetor2(x, 5) = "R" Then
                        x = x + 1
                    ElseIf Vetor2(x, 5) = "P" Then
                        Vetor2(x, 5) = "C"
                        Vetor2(x, 6) = "Compromissado"
                        ExisteStatus = True
                        EntrouDupl = True
                        x = x + 1
                    End If
                Wend
                If ExisteStatus = False Then
                    MsgBox "O Status de uma das Parcelas deve ser 'Compromissado'!", vbCritical, "ATENÇÃO"
                    ConsistenciaStatus = False
                    Exit Function
                Else
                    ConsistenciaStatus = True
                    Exit Function
                End If
            Else
                'Se o status for Realizado, todas as parcelas deve ser realizadas
                While x <= Vetor2.UpperBound(1)
                    If Vetor2(x, 5) = "R" Then
                        ExisteStatus = True
                        x = x + 1
                    ElseIf Vetor2(x, 5) = "C" Then
                        ExisteStatus = False
                        x = Vetor2.UpperBound(1) + 1
                    ElseIf Vetor2(x, 5) = "P" Then
                        Vetor2(x, 5) = "R"
                        Vetor2(x, 6) = "Realizado"
                        ExisteStatus = True
                        EntrouDupl = True
                        x = x + 1
                    End If
                Wend
                If ExisteStatus = False Then
                    MsgBox "O Status das Parcelas deve ser 'Realizado'!", vbCritical, "ATENÇÃO"
                    ConsistenciaStatus = False
                    Exit Function
                Else
                    ConsistenciaStatus = True
                    Exit Function
                End If
            End If
        End If
    End If
    ConsistenciaStatus = True
End Function

Sub subCarregaVetores()

    Dim XLT_SQL As String
    
    XLT_SQL = "SELECT * FROM ConsFINCompDuplicata WHERE dupl_nr_fatura = " & NFatura
    subCarregaVetor XLT_SQL, Array("dupl_nr_duplicata", "dupl_dt_vencimento", "ValorDuplicata", "dupl_vl_GlosaDevolucao", "Valor", "dupl_tx_status", "status", "dupl_tx_tipopagrec", "tipoPagto", "dupl_tx_docpagrec", "dupl_dt_pagrec", "coco_cd_codigo", "BAEmpresa", "bafo_cd_codigo", "dupl_cd_duplicata"), Vetor2, TDBGrid2
    
    XLT_SQL = "SELECT DescontosNF.*,DescontosImpostos.desc_tx_descricao, (DescontosNF.deen_vl_valor / NotasFiscais.nofi_vl_valor) ValorPercentual FROM DescontosNF LEFT JOIN DescontosImpostos ON DescontosNF.desc_cd_desconto = DescontosImpostos.desc_cd_desconto INNER JOIN NotasFiscais ON NotasFiscais.nofi_nr_fatura = DescontosNF.deen_nr_fatura WHERE DescontosNF.deen_nr_fatura = " & NFatura
    subCarregaVetor XLT_SQL, Array("desc_tx_descricao", "deen_dt_prevrecolhimento", "deen_vl_valor", "desc_cd_desconto", "deen_nr_fatura", "ValorPercentual", "deen_tx_Observacao"), Vetor1, TDBGrid1
        
    XLT_SQL = "SELECT DuplDescAcresc.* from DuplDescAcresc LEFT JOIN Duplicatas ON Duplicatas.dupl_cd_duplicata = DuplDescAcresc.dupl_cd_duplicata Where Duplicatas.dupl_nr_fatura = " & NFatura
    CarregaVetorDescAcresc XLT_SQL, Array("dupl_cd_duplicata", "deac_cd_descacresc", "dude_vl_descacresc"), Vetor4, 3
      
    XLT_SQL = "SELECT ItensNF.* from ItensNF WHERE ItensNF.nofi_cd_NotaFiscal  = " & Chave
    CarregaVetorItens XLT_SQL, Array("itnf_cd_Codigo", "itnf_nr_QtdItens", "itnf_tx_Descricao", "itnf_vl_Valor"), Vetor5, GrdItensNota
      
    If XDistribuido <> "N" Then 'foi realizada distribuição
        XLT_SQL = "SELECT * FROM ConsFINDistribNota WHERE nofi_cd_notafiscal = " & Chave & " and nofi_cd_notafiscal = " & Chave & ""
        subCarregaVetor XLT_SQL, Array("cere_cd_pcr", "cere_cd_estruturado", "plco_cd_conta", "plco_cd_codreduzido", "ValorDistrib", "dist_vl_GlosaDevolucao", "dist_vl_valor", "percentual", "iden_cd_Projeto", "iden_tx_Descricao"), Vetor3, TDBGrid3
    End If
End Sub

Function VerificaValores() As Boolean
    Dim SomaDesc As Double
    Dim Somadupl As Double
    Dim Sql As String
    Dim XEntrouDupl As Boolean
    Dim XEntrouDesc As Boolean

    'VerificaValores = False
    XEntrouDupl = EntrouDupl
    XEntrouDesc = EntrouDesc
    If XInserir = "A" Then
        If XTipoFatura <> 4 Then 'não possui fatura
            If Not XEntrouDupl Then
                XEntrouDupl = True
            End If
            If Not XEntrouDesc Then
                XEntrouDesc = True
            End If
        End If
    End If
    
    If XEntrouDesc Then
        If Vetor1(0, 0) <> Empty Or Vetor2(0, 0) <> Empty Then
            SomaDesc = funSomaColuna(Vetor1, 2)
            Somadupl = funSomaColuna(Vetor2, 2)
            If Format(TxtValor.Text, "standard") <> Format((Somadupl + SomaDesc), "standard") Then
            
            
            If CDbl(TxtValor.Text) <> (Somadupl + SomaDesc) Then ' este if estava comentado
                MsgBox "A soma das Parcelas com os Descontos é diferente do valor bruto da Nota!", vbCritical, "ATENÇÃO"
                TabNotasFiscais.Tab = 1
                If Format(TxtValor.Text, "standard") > Format((Somadupl + SomaDesc), "standard") Then
                    CmdInsereduplicata_Click
                    TxtValorDuplicata.Text = (CDbl(TxtValor.Text) - (Somadupl + SomaDesc))
                End If
                VerificaValores = True
                Exit Function
            End If
        End If
    ElseIf XEntrouDupl Then
        If Vetor2(0, 0) <> Empty Then
            Somadupl = funSomaColuna(Vetor2, 2)
            If Format(TxtValor.Text, "standard") <> Format(Somadupl, "standard") Then
                MsgBox "A soma das Parcelas é diferente do valor bruto da Nota!", vbCritical, "ATENÇÃO"
                TabNotasFiscais.Tab = 1
                If Format(TxtValor.Text, "standard") > Format(Somadupl, "standard") Then
                    CmdInsereduplicata_Click
                    TxtValorDuplicata.Text = Format((CDbl(TxtValor.Text) - Somadupl), "standard")
                End If
                VerificaValores = True
                Exit Function
            End If
        Else 'entrou na orelha, mas não cadasrou nenhuma duplicata
            If CboStatus.ListIndex = "2" And Tipo = "0" Then
                MsgBox "A composição da Duplicata é obrigatória para Notas Fiscais com status 'Realizado'.", vbCritical, "ATENÇÃO"
                VerificaValores = True
                Exit Function
            Else
                EntrouDupl = False
            End If
        End If
    ElseIf Not XEntrouDupl And CboStatus.ListIndex = "2" And Tipo = "0" Then 'Não entrou na orelha de duplicata é realizada e não compoe duplicata automat.
        MsgBox "A composição da Duplicata é obrigatória para Notas Fiscais com status 'Realizado'.", vbCritical, "ATENÇÃO"
        VerificaValores = True
        Exit Function
    End If
  End If
End Function

Sub InsereRegistroVetorDupl(VetorCampos As Variant, Vetor As XArray, Grid As TDBGrid)  'Carrega o vetores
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
    For x = 0 To Grid.Columns.Count - 2
        subSetaVal Vetor, Cont, x, FunNulo(VetorCampos(x))
    Next
    With Grid
        .ReBind
    End With
End Sub

Function ExisteDistribuicao(Numchaves As Byte, coluna As Variant, valor As Variant, Vetor As XArray, Grid As TDBGrid) As Boolean
    Dim Cont As Integer, Achou As Boolean
    Dim x As Integer, y As Integer
    
    'Verifica se o registro está cadastrado no vetor
    
    ExisteDistribuicao = False
    
    While x <= Vetor.UpperBound(1)
        If Vetor(x, coluna(0)) = CStr(valor(0)) Then
            If Numchaves = 1 Then
                ExisteDistribuicao = True
                x = Vetor.UpperBound(1)
            Else
                Achou = True
                y = 1
                While Achou And y <= Numchaves - 1
                    'If coluna(Y) <> Valor(Y) Then
                    If Vetor(x, coluna(y)) <> CStr(valor(y)) Then
                        Achou = False
                    End If
                    y = y + 1
                Wend
                If Achou Then
                    ExisteDistribuicao = True
                    x = Vetor.UpperBound(1)
                End If
            End If
        End If
        x = x + 1
    Wend
End Function

Sub HabilitaControles()
    'Documento NFFS só gera parcela automática quando o status é previsto
    PanNotasFiscais.Enabled = True
    CboFornecedor.Enabled = True
    DtpEntrada.Enabled = True
    DtpEmissao.Enabled = True
    TxtValor.Enabled = True
    CboHistorico.Enabled = True
    CmdLimparHistorico.Enabled = True
    LblValorLiquido1.Enabled = True
    If OptDistribuicao.Value = True Then
        TabApropriacao.TabEnabled(0) = False
        TabApropriacao.TabEnabled(1) = True
        MskPcr.Enabled = False
        CboPcr.Enabled = False
        Mskconta.Enabled = False
        CboPlanoContas.Enabled = False
    Else
        TabApropriacao.TabEnabled(0) = True
        TabApropriacao.TabEnabled(1) = False
        MskPcr.Enabled = True
        CboPcr.Enabled = True
        Mskconta.Enabled = True
        CboPlanoContas.Enabled = True
    End If

    If CboStatus.ListIndex = 0 Then 'Compromissado
        DtpPagamento.Enabled = False
    ElseIf CboStatus.ListIndex = 1 Then 'Realizado
        DtpPagamento.Enabled = True
        TxtDocPagto2.Enabled = True
    End If
End Sub

Sub DesabilitaRealizado(XLT_DOCUMENTO As String, XLB_TRUEFALSE As Boolean)
    If XLT_DOCUMENTO = "Nota" Then
        PanNotasFiscais.Enabled = True
        CboStatus.Enabled = False
        CboFornecedor.Enabled = False
        TxtSerie.Enabled = False
        DtpEntrada.Enabled = False
        DtpEmissao.Enabled = False
        TxtValor.Enabled = False
        CboHistorico.Enabled = False
        CmdLimparHistorico.Enabled = False
        
        If OptDistribuicao.Value = True Then
            TabApropriacao.TabEnabled(0) = False
            TabApropriacao.TabEnabled(1) = True
            MskPcr.Enabled = False
            CboPcr.Enabled = False
            Mskconta.Enabled = False
            CboPlanoContas.Enabled = False
        Else
            TabApropriacao.TabEnabled(0) = True
            TabApropriacao.TabEnabled(1) = False
            MskPcr.Enabled = True
            CboPcr.Enabled = True
            Mskconta.Enabled = True
            CboPlanoContas.Enabled = True
        End If
        CmdInsereduplicata.Enabled = False
        CmdAlteraduplicata.Enabled = False
        CmdExcluiduplicata.Enabled = False
        CmdInsereDesconto.Enabled = False
        CmdExcluiDesconto.Enabled = False
   Else
        TxtDuplicata.Enabled = XLB_TRUEFALSE
        TxtValorDuplicata.Enabled = XLB_TRUEFALSE
        CboStatusduplicata.Enabled = XLB_TRUEFALSE
        CboTipoPagto2.Enabled = XLB_TRUEFALSE
        CboCCorrente2.Enabled = XLB_TRUEFALSE
        TxtDocPagto2.Enabled = XLB_TRUEFALSE
        DtpVencimento.Enabled = XLB_TRUEFALSE
        DtpPagamento.Enabled = XLB_TRUEFALSE
        CmdConfirmaduplicata.Enabled = XLB_TRUEFALSE
    End If
    
    
End Sub

Sub DesabilitaBotoes()
    If TabNotasFiscais.Tab = 1 Then
        CmdInsereduplicata.Enabled = False
        CmdAlteraduplicata.Enabled = False
        CmdExcluiduplicata.Enabled = False
    ElseIf TabNotasFiscais.Tab = 2 Then
        CmdInsereDesconto.Enabled = False
        CmdExcluiDesconto.Enabled = False
    ElseIf TabNotasFiscais.Tab = 3 Then
        CmdInsereDistribuicao.Enabled = False
        CmdRemoverDistribuicao.Enabled = False
        CmdAlteraDistribuicao.Enabled = False
    ElseIf TabNotasFiscais.Tab = 4 Then
        CmdInsItem.Enabled = False
        CmdExcItem.Enabled = False
        CmdAltItem.Enabled = False
    End If
End Sub
                                                        
Sub HabilitaBotoes()
    If TabNotasFiscais.Tab = 1 Then
        CmdInsereduplicata.Enabled = True
        CmdAlteraduplicata.Enabled = True
        CmdExcluiduplicata.Enabled = True
    ElseIf TabNotasFiscais.Tab = 2 Then
        CmdInsereDesconto.Enabled = True
        CmdExcluiDesconto.Enabled = True
    ElseIf TabNotasFiscais.Tab = 3 Then
        CmdInsereDistribuicao.Enabled = True
        CmdRemoverDistribuicao.Enabled = True
        CmdAlteraDistribuicao.Enabled = True
    ElseIf TabNotasFiscais.Tab = 4 Then
        CmdInsItem.Enabled = True
        CmdExcItem.Enabled = True
        CmdAltItem.Enabled = True
    End If
End Sub

Sub PreencheCampos(XForm As String)
    Dim Sql As String
    Dim ResDoc As Object
    Dim ResDist As Object
    Dim RESDUPL As Object
    Dim ResNota As Object
    Dim x As Integer
        
    'Tab 0
    SubQOpenRecordset ResNota, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal =" & Chave, "Estatico"
    If Not (ResNota.BOF And ResNota.EOF) Then
        XTipoFatura = ResNota!nofi_tx_tipofatura
        XValorBruto = ResNota!nofi_vl_valor
        Status = ResNota!nofi_tx_status
        If Status = "C" Then 'Compromissado
               Status = "0"
        ElseIf Status = "R" Then 'Realizado
               Status = "1"
        End If
        CboStatus.ListIndex = Status
        If Not IsNull(ResNota!focl_cd_forncli) Then
            CboFornecedor.BoundText = ResNota!focl_cd_forncli
        End If
        
        'Verifica se existe Glosa
        If Not IsNull(ResNota!nofi_cd_notaGlosaDev) Then
            LblDevolucao.Caption = "Glosa: "
            LblEmissao.Left = 2700
            DtpEmissao.Left = 3615
            LblValor1.Left = 5215
            TxtValor.Left = 5825
            TxtValor.Width = 1305
            LblDevolucao.Left = 6880
            LblDevolucao.Width = 975
            TxtDevolucao.Left = 7870
            TxtDevolucao.Width = 1050
            
            TDBGrid2.Columns("Valor Líquido").Visible = True
            TDBGrid2.Columns(3).Caption = "Glosa"
            TDBGrid2.Columns(3).Visible = True
            
            TDBGrid3.Columns("Valor Líquido").Visible = True
            TDBGrid3.Columns(5).Caption = "Glosa"
            TDBGrid3.Columns(5).Visible = True
        End If
        
        If ResNota!nofi_tx_distribuir = "S" Then
            OptDistribuicao.Value = True
            TabApropriacao.TabEnabled(0) = False
            TabApropriacao.TabEnabled(1) = True
            XDistribuido = "S"
        Else
            OptApropriacao.Value = True
            TabApropriacao.TabEnabled(0) = True
            TabApropriacao.TabEnabled(1) = False
            XDistribuido = "N"
        End If

        DtpEntrada.Value = Format$(ResNota!nofi_dt_entrada, "DD/MM/YY")
        DtpEmissao.Value = Format$(ResNota!nofi_dt_emissao, "DD/MM/YY")
        TxtSerie.Text = FunNulo(ResNota!nofi_tx_serie)
        CboHistorico.Text = FunNulo(ResNota!nofi_tx_historico)
        If Not IsNull(ResNota!nofi_vl_valor) Then
            TxtValor.Text = Format$(ResNota!nofi_vl_valor, "standard")
        End If
        PanNumDoc.Caption = "Nº Doc.: " + ResNota!nofi_nr_documento
        TxtDocSubstituido.Text = FunNulo(ResNota!nofi_nr_DocSubstituido)
        TxtDocSubstituido.Enabled = False
        PanNumDoc.Visible = True
    End If
    CboContrato.BoundText = FunNulo(ResNota!cofa_cd_codigo)
    TxtObservacao.Text = FunNulo(ResNota!nofi_tx_observacao)
    ResNota.Close
    
    TxtDevolucao.Text = Format(funSomaColuna(Vetor2, 3), "standard")
    If Vetor1(0, 0) <> Empty Then
       LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
    Else
        LblValorLiquido1.Caption = Format$(CDbl(TxtValor.Text) - CDbl(TxtDevolucao), "##,##0.00")
    End If
    If XDistribuido = "N" Then 'É previsto ou não foi realizada distribuição e sim apropriação
        SubQOpenRecordset ResDist, "SELECT Distribuicao.*,PlanoContas.plco_cd_codreduzido, PlanoContas.plco_tx_desccontabil,CentroResultados.cere_cd_estruturado ,CentroResultados.cere_tx_descricao FROM ((Distribuicao LEFT JOIN PlanoContas ON Distribuicao.plco_cd_conta = PlanoContas.plco_cd_conta) LEFT JOIN CentroResultados ON Distribuicao.cere_cd_pcr = CentroResultados.cere_cd_pcr) where nofi_cd_notafiscal =" & Chave, "Estatico"
        If Not (ResDist.BOF And ResDist.EOF) Then
           MskPcr.PromptInclude = False
           MskPcr.Text = ResDist!cere_cd_estruturado
           MskPcr.PromptInclude = True
           CboPcr.BoundText = MskPcr.Text
           Mskconta.Text = ResDist!plco_cd_CodReduzido
           CboPlanoContas.BoundText = Mskconta.Text
           CboIdentificador2.BoundText = FunNulo(ResDist!iden_cd_Projeto)
           OptApropriacao.Value = True
        End If
        ResDist.Close
    Else
        OptDistribuicao.Value = True
    End If
End Sub

Sub CarregaVetorItens(Sql As String, VetorCampos As Variant, Vetor As XArray, Grid As TDBGrid)   'Carrega o vetores
    Dim ResAvaliacao As Object
    Dim Cont As Integer
    Dim x As Integer
    Dim XLF_TOTAL As Currency
    
    'sql - string sql com a tabela ou consulta para carregar o vetor e o grid
    'VetorCampos - vetor simples com os campos na respectiva ordem do grid
    'Vetor - vetor que será preenchido
    'Grid - grid que será preenchido
    
    SubQOpenRecordset ResAvaliacao, Sql, Estatico
    Vetor.ReDim 0, 0, 0, Grid.Columns.Count - 1
    Vetor.Clear
    Grid.Array = Vetor
    If Not (ResAvaliacao.EOF And ResAvaliacao.BOF) Then
        ResAvaliacao.MoveFirst
        Do While Not ResAvaliacao.EOF
            If Vetor.UpperBound(1) <> 0 Or Vetor(0, 0) <> Empty Then
                Vetor.Insert 1, Vetor.UpperBound(1) + 1
            End If
            Cont = Vetor.UpperBound(1)
            For x = 0 To Grid.Columns.Count - 1
                If x = Grid.Columns.Count - 1 Then
                    subSetaVal Vetor, Cont, x, ResAvaliacao(VetorCampos(1)) * ResAvaliacao(VetorCampos(3))
                    XLF_TOTAL = XLF_TOTAL + Vetor(Cont, 4)
                Else
                    If VetorCampos(x) <> "" Then
                        subSetaVal Vetor, Cont, x, FunNulo(ResAvaliacao(VetorCampos(x)))
                    End If
                End If
            Next
            ResAvaliacao.MoveNext
        Loop
    End If
    
    With Grid
        .ReBind
    End With
    LblTotalItens = Format(XLF_TOTAL, "Standard")
    
    ResAvaliacao.Close
End Sub

Sub CarregaVetorDescAcresc(Sql As String, VetorCampos As Variant, Vetor As XArray, Tam As Integer)    'Carrega o vetores
    Dim ResAvaliacao As Object
    Dim Cont As Integer
    Dim x As Integer
    
    'Carrega os valores no vetor
    
    'sql - string sql com a tabela ou consulta para carregar o vetor e o grid
    'VetorCampos - vetor simples com os campos na respectiva ordem do grid
    'Vetor - vetor que será preenchido
    'Grid - grid que será preenchido
    
    SubQOpenRecordset ResAvaliacao, Sql, Estatico
    Vetor.ReDim 0, 0, 0, Tam - 1
    Vetor.Clear
    If Not (ResAvaliacao.EOF And ResAvaliacao.BOF) Then
        ResAvaliacao.MoveFirst
        Do While Not ResAvaliacao.EOF
            If Vetor.UpperBound(1) <> 0 Or Vetor(0, 0) <> Empty Then
                Vetor.Insert 1, Vetor.UpperBound(1) + 1
            End If
            Cont = Vetor.UpperBound(1)
            For x = 0 To Tam - 1
                subSetaVal Vetor, Cont, x, FunNulo(ResAvaliacao(VetorCampos(x)))
            Next
            ResAvaliacao.MoveNext
        Loop
    End If
    ResAvaliacao.Close
End Sub

Function ChecarCamposOrelhaPrincipal() As Boolean
    ChecarCamposOrelhaPrincipal = True
    If TabNotasFiscais.Tab = 0 Then
        If FunObrigatorioCBOX(CboStatus, "Status é Obrigatório") Then Exit Function
        If FunObrigatorioCBO(CboFornecedor, "Fornecedor é Obrigatório") Then Exit Function
        If CboStatus.ListIndex <> 0 Then
            If IsNull(DtpEmissao.Value) Then
                MsgBox "Data de Emissão é Obrigatória", vbCritical + vbOKOnly, "ATENÇÃO"
                Exit Function
            End If
        End If
        If XDistribuido = "N" And OptApropriacao.Value = True Then
            If FunObrigatorioCBO(CboPcr, "Centro Custo é Obrigatório") Then Exit Function
            If FunObrigatorioMSK(Mskconta, "Conta Contábil é Obrigatória") Then Exit Function
        End If
        
        If FunObrigatorioTXT(TxtValor, "Valor é Obrigatório") Then
            Exit Function
        Else
            'MODIFICACAO #1
            'AUTOR: EVERALDO
            'DATA: 05/09/12
            'COMENTARIO: As linhas abaixo foram comentadas para que se possa inserir um item zerado.
            'Isso é relevante quando é preciso emitir uma nf complementar de inss de uma reteção
            'de uma nota anterior que não foi feita na data correta
'            If txtValor = "0,00" Then
'                MsgBox "Não é permitido cadastrar um valor 'zero' para um documento.", vbCritical + vbOKOnly, "ATENÇÃO"
'                Exit Function
'            End If
        End If
        
    Else
        If FunObrigatorioCBO(CboFornecedor, "Fornecedor é Obrigatório") Then Exit Function
        If IsNull(DtpEmissao.Value) Then
            MsgBox "Data de Emissão é Obrigatória", vbCritical + vbOKOnly, "ATENÇÃO"
            Exit Function
        End If
        If FunObrigatorioTXT(TxtValor, "Valor é Obrigatório") Then Exit Function
    End If
    ChecarCamposOrelhaPrincipal = False
End Function

Function ChecarCamposOrelhaSecundaria() As Boolean
    ChecarCamposOrelhaSecundaria = True
    If TabNotasFiscais.Tab = 2 Then
        If FunObrigatorioCBO(CboContrato, "Contrato é Obrigatório") Then Exit Function
        'If FunObrigatorioCBO(CboIdentificador2, "Identificador é Obrigatório") Then Exit Function
    End If
    ChecarCamposOrelhaSecundaria = False
End Function

Function ChecarCampoContrato() As Boolean
    Dim XLT_SQL As String
    Dim XLO_RECORDSET As New ADODB.Recordset
    
    ChecarCampoContrato = True
    If CboContrato.BoundText <> "" Then
        XLT_SQL = "SELECT * FROM ContratosFATS WHERE cofa_cd_Codigo = " & CboContrato.BoundText & ""
        SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
        
        If TabNotasFiscais.Tab = 3 Then
            If IsNull(XLO_RECORDSET!cofa_vl_Pis) And IsNull(XLO_RECORDSET!cofa_vl_ISS) And IsNull(XLO_RECORDSET!cofa_vl_INSS) And IsNull(XLO_RECORDSET!cofa_vl_COFINS) And IsNull(XLO_RECORDSET!cofa_vl_CSLL) And IsNull(XLO_RECORDSET!cofa_vl_IRPJ) Then
                MsgBox "Não existe nenhum imposto cadastrado para o contrato escolhido. Favor cadastrar algum imposto antes de emitir Nota Fiscal!", vbCritical + vbOKOnly, "ATENÇÃO"
                Exit Function
            End If
        End If
    End If
    ChecarCampoContrato = False
End Function

Function ChecarCampos() As Boolean
    ChecarCampos = True
    
    If TabNotasFiscais.Tab = 1 Then
        If FunObrigatorioTXT(TxtValorDuplicata, "O preenchimento do campo Valor é obrigatório.") Then Exit Function
        If FunObrigatorioCBOX(CboTipoPagto2, "O preenchimento do campo Tipo Recebimento é obrigatório.") Then Exit Function
        If FunObrigatorioCBO(CboCCorrente2, "O preenchimento do campo Conta Corrente é obrigatório.") Then Exit Function
        If CboStatusduplicata.ListIndex = 1 Then
            If IsNull(DtpPagamento.Value) Then
                MsgBox "Data do Pagamento é Obrigatória", vbCritical + vbOKOnly, "ATENÇÃO"
                Exit Function
            End If
        End If
    ElseIf TabNotasFiscais.Tab = 3 Then
        If FunObrigatorioTXT(TxtVldistribuicao, "O preenchimento do campo Valor é obrigatório.") Then Exit Function
        If FunObrigatorioCBO(CboPcr2, "O preenchimento do campo Centro Custo é obrigatório.") Then Exit Function
        If FunObrigatorioMSK(MskConta2, "O preenchimento do campo Centro Contábil é obrigatório.") Then Exit Function
    End If
    
    ChecarCampos = False
End Function

Sub PrepararInsercao()
    If TabNotasFiscais.Tab = 0 Then
        CboFornecedor.Text = ""
        TxtSerie.Text = ""
        DtpEntrada.Value = Format$(Now, "dd/mm/yy")
        DtpEmissao.Value = Format$(Now, "dd/mm/yy")
        TxtValor.Text = ""
        CboHistorico.Text = ""
        LblValorLiquido1.Caption = ""
        
        'TabAuxiliar (0)
        MskPcr.Mask = ""
        MskPcr.Text = ""
        MskPcr.Mask = pPCRmascara
        CboPcr.Text = ""
        Mskconta.Mask = ""
        Mskconta.Text = ""
        CboPlanoContas.Text = ""
        CboIdentificador2.Text = ""
        PanNumDoc.Visible = False
   ElseIf TabNotasFiscais.Tab = 2 Then
        DtpVencDesconto.Value = Format(Now, "dd/mm/yy")
        TxtValorDesconto.Text = ""
        CboDescontos.Text = ""
        TxtObservacaoDesconto.Text = ""
        
   ElseIf TabNotasFiscais.Tab = 1 Then
        If Vetor2.UpperBound(1) > 0 Then
            TxtDuplicata.Text = Chr(66 + Vetor2.UpperBound(1))
        Else
            If Vetor2(0, 0) <> Empty Then
                TxtDuplicata.Text = "B"
            Else
                TxtDuplicata.Text = "A"
            End If
        End If
        TxtDuplicata.Enabled = False
        'TxtDuplicata.Text = ""
        If LblValorLiquido1.Caption <> "" And LblValorTotal.Caption <> "" Then
            TxtValorDuplicata.Text = Format(((LblValorLiquido1.Caption + CDbl(TxtDevolucao.Text)) - LblValorTotal.Caption), "standard")
        Else
            TxtValorDuplicata.Text = ""
        End If
        If Not IsNull(DatFornecedor.Recordset.Fields("focl_tx_TipoPag")) Then
            CboTipoPagto2.ListIndex = DatFornecedor.Recordset.Fields("focl_tx_TipoPag")
        Else
            CboTipoPagto2.ListIndex = 0
        End If
        TxtDocPagto2.Text = ""
        CboCCorrente2.Text = ""
        CboStatusduplicata.ListIndex = 0
        DtpVencimento.Value = Format(Now, "dd/mm/yy")
        DtpPagamento.Value = Null
        
    ElseIf TabNotasFiscais.Tab = 3 Then
        TxtPercDistribuicao.Text = ""
        If LblValorNota.Caption <> "" Then
            If LblValorTotalDistrib.Caption = "" Then
                LblValorTotalDistrib.Caption = "0"
            End If
            TxtVldistribuicao.Text = Format(CStr(CDbl(LblValorNota.Caption) - CDbl(LblValorTotalDistrib.Caption)), "standard")
            Call TxtVldistribuicao_LostFocus
        End If
        MskPcr2.Mask = ""
        MskPcr2.Text = ""
        MskPcr2.Mask = pPCRmascara
        CboPcr2.Text = ""
        MskConta2.Mask = ""
        MskConta2.Text = ""
        CboPlanoContas2.Text = ""
        CboContrato.Text = ""
'    ElseIf TabNotasFiscais.Tab = 4 Then
'        TxtQtdItem.Text = ""
'        TxtValorItem.Text = ""
'        If LblValorNota.Caption <> "" Then
'            If LblValorTotalItens.Caption = "" Then
'                LblValorTotalItens.Caption = "0"
'            End If
'            TxtValorItem.Text = Format(CStr(CDbl(LblValorNotaItem.Caption) - CDbl(LblValorTotalItens.Caption)), "standard")
'            Call TxtVldistribuicao_LostFocus
'        End If
'        TxtDescricaoItem.Text = ""
    End If
End Sub

Private Sub CboCCorrente2_Change()
    If CboCCorrente2.Text <> "" Then
        DatContaCorrente.Recordset.Bookmark = CboCCorrente2.SelectedItem
    End If
End Sub

Private Sub CboContrato_Change()
   If CboContrato.Text <> "" Then
        DatContrato.Recordset.Bookmark = CboContrato.SelectedItem
        If Not IsNull(DatContrato.Recordset.Fields("cere_cd_estruturado")) Then
            CboPcr.BoundText = DatContrato.Recordset.Fields("cere_cd_estruturado")
        End If
    End If
End Sub

Private Sub CboDescontos_Change()
    If CboDescontos.Text <> "" And EntSaida = "S" And EntrouDupl Then
        DatDescontosNF.Recordset.Bookmark = CboDescontos.SelectedItem
        If Vetor2(0, 1) <> Empty Then
            If DatDescontosNF.Recordset.Fields("desc_tx_tipobase") = "2" Then
                DtpVencDesconto.Value = Format$(Vetor2(0, 1), "DD/MM/YY")
            ElseIf Not IsNull(DatDescontosNF.Recordset.Fields("desc_tx_diarecolhimento")) Then
                    Dim Ano As Integer
                    Dim Mes As Integer
                    
                    Ano = Year(CDate(Vetor2(0, 1)))
                    Mes = Month(CDate(Vetor2(0, 1)))
                    If Mes = 12 Then
                       Mes = 1
                    Else
                       Mes = Mes + 1
                    End If
                    DtpVencDesconto.Value = Format$(DateSerial(Ano, Mes, DatDescontosNF.Recordset.Fields("desc_tx_diarecolhimento")), "dd/mm/yy")
                Else
                    DtpVencDesconto.Value = Format(Now, "dd/mm/yy")
            End If
        End If
    End If
End Sub

Private Sub CboFornecedor_Change()
    If CboFornecedor.Text <> "" Then
        DatFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
        If Not IsNull(DatFornecedor.Recordset.Fields("cere_cd_estruturado")) Then
            CboPcr.BoundText = DatFornecedor.Recordset.Fields("cere_cd_estruturado")
        End If
        
        If Not IsNull(DatFornecedor.Recordset.Fields("CodRedRecDesp")) Then
            CboPlanoContas.BoundText = DatFornecedor.Recordset.Fields("CodRedRecDesp")
        End If
        
       If ((XInserir = "I") Or (XCopiar = "C")) Then
            subConectarControleDadosNV DatContrato, "SELECT * FROM ConsFATContratosFats WHERE (cofa_dt_fimaditivos >= CAST(FLOOR(CAST(getDate() AS FLOAT)) AS DATETIME) or cofa_dt_fimaditivos is null) AND cofa_dt_inicio IS NOT NULL AND focl_cd_forncli = " & DatFornecedor.Recordset.Fields("focl_cd_forncli") & " AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY descricao ", Estatico
        Else
            subConectarControleDadosNV DatContrato, "SELECT * FROM ConsFATContratosFats WHERE focl_cd_forncli = " & DatFornecedor.Recordset.Fields("focl_cd_forncli") & " AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY descricao ", Estatico
            CboContrato.Text = ""
        End If
    End If
End Sub

Private Sub CboFornecedor_Click(Area As Integer)
'    If CboFornecedor.Text <> "" And EntSaida = "S" Then
'        subConectarControleDadosNV DatBancoFornecedor, "SELECT * FROM ConsFINBancoForn WHERE focl_cd_forncli = " & CboFornecedor.BoundText, Estatico
'    End If
End Sub

Private Sub CboFornecedor_DblClick(Area As Integer)
    Dim ChaveTemp As Variant
    
    ChaveTemp = Chave
        
    FornClie = "C" 'Cliente
    Pessoa = "J" 'Pessoa Jurídica
    
    XFormForn = "FrmNotasFiscais"
    FrmFornecedores.Show 1
    Chave = ChaveTemp
    Set Formulario = FrmNotasFiscais
    FrmNotasFiscais.DatFornecedor.Refresh
    FrmNotasFiscais.CboFornecedor.BoundText = XGV_FornNotaFiscal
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
            CboPlanoContas.BoundText = Mskconta.Text
            CboPlanoContas.SetFocus
            Exit Sub
        End If
        Mskconta.Text = CboPlanoContas.BoundText
    End If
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
    End If
End Sub

Private Sub CboStatus_Change()
    If CboStatus.Text <> "" Then
        HabilitaControles
        ConsistenciaStatus
    End If
End Sub

Private Sub CboStatus_Click()
    HabilitaControles
End Sub

Private Sub CboStatusduplicata_click()
    If CboStatusduplicata.ListIndex = 1 Then
        TxtDocPagto2.Enabled = True
        DtpPagamento.Enabled = True
        DtpPagamento.Value = DtpVencimento.Value
    Else
        TxtDocPagto2.Text = ""
        TxtDocPagto2.Enabled = False
        DtpPagamento.Value = Null
        DtpPagamento.Enabled = False
    End If
    
End Sub

Private Sub chbExibirContratosInativos_Click()
    If chbExibirContratosInativos.Value = 1 Then
        subConectarControleDadosNV DatContrato, "SELECT * FROM ConsFATContratosFats WHERE focl_cd_forncli = " & DatFornecedor.Recordset.Fields("focl_cd_forncli") & " AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY descricao ", Estatico
    Else
        subConectarControleDadosNV DatContrato, "SELECT * FROM ConsFATContratosFats WHERE (cofa_dt_fimaditivos >= CAST(FLOOR(CAST(getDate() AS FLOAT)) AS DATETIME) or cofa_dt_fimaditivos is null) AND cofa_dt_inicio IS NOT NULL AND focl_cd_forncli = " & DatFornecedor.Recordset.Fields("focl_cd_forncli") & " AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY descricao ", Estatico
    End If
End Sub

Private Sub CmdAlteraDesconto_Click()
    If TabNotasFiscais.Tab = 2 Then
        FrmNotasFiscais.MousePointer = vbHourglass
        'If ExisteChave(1, Array("4"), Array(Fatura), Vetor1, TDBGrid1) Then Exit Sub
        ChaveD = -1
        XDesconto = "A"
        
        PrepararInsercao
        CboDescontos.BoundText = TDBGrid1.Columns("codigo").Text
        xcod = CboDescontos.BoundText
        'If TDBGrid1.Columns("Vencimento") <> Null Or TDBGrid1.Columns("Vencimento") <> "" Then
        If IsDate(TDBGrid1.Columns("Vencimento")) Then
            DtpVencDesconto.Value = Format(TDBGrid1.Columns("Vencimento").Text, "dd/mm/yy")
        End If
        
        TxtValorDesconto.Text = Format(TDBGrid1.Columns("Valor").Text, "standard")
        TxtObservacaoDesconto.Text = TDBGrid1.Columns("Observação").Text
        
        pandescontos.Visible = True
        pandescontos.Enabled = True
        CboDescontos.SetFocus
        DesabilitaBotoes
        FrmNotasFiscais.MousePointer = vbDefault
    End If
End Sub

Private Sub CmdAlteraDistribuicao_Click()

    On Error GoTo TrataErro
    
    If TabNotasFiscais.Tab = 3 Then
        
        DesabilitaBotoes
        TDBGrid3.Enabled = False
        
        PanDistribuicao.Visible = True
        PanDistribuicao.Enabled = True
        XDistribuicao = "A"
        
        MskPcr2.Text = TDBGrid3.Columns(1).Text
        CboPcr2.BoundText = MskPcr2.Text
        XPcr = CboPcr2.BoundText
        MskConta2.Text = TDBGrid3.Columns(3).Text
        CboPlanoContas2.BoundText = MskConta2.Text
        xcc = MskConta2.Text
        TxtVldistribuicao.Text = Format(CDbl(TDBGrid3.Columns(4).Text), "standard")
        TxtPercDistribuicao.Text = Mid(TDBGrid3.Columns(7).Text, 1, (Len(TDBGrid3.Columns(7).Text) - 1))
        CboIdentificador.BoundText = TDBGrid3.Columns(8).Text
        CboIdentificador.Text = TDBGrid3.Columns(9).Text
        
        DesabilitaBotoes
        MskPcr2.SetFocus
        
        Exit Sub
    End If

TrataErro:

  funTrataErros (ComMensagem)

End Sub

Private Sub CmdAlteraduplicata_Click()
    Dim Status As String
    Dim x As Integer
    
    If TabNotasFiscais.Tab = 1 Then
        DesabilitaBotoes
        TDBGrid1.Enabled = False
        
        PnlCompDuplicata.Visible = True
        PnlCompDuplicata.Enabled = True
        
        XDuplicata = "A"
        
        TxtDuplicata.Text = TDBGrid2.Columns("Código").Text
        DtpVencimento.Value = Format$(TDBGrid2.Columns("Vencimento").Text, "DD/MM/YY")
        TxtValorDuplicata.Text = Format$(TDBGrid2.Columns("Valor"), "standard")
        If TDBGrid2.Columns("CodStatus") = "C" Then 'Compromissado
               Status = "0"
        ElseIf TDBGrid2.Columns("CodStatus") = "R" Then 'Realizado
               Status = "1"
        ElseIf TDBGrid2.Columns("CodStatus") = "P" Then 'Previsto(qdo altera o status de uma nota Prevista)
            If CboStatus.Text = "Compromissado" Then
               Status = "0"
            ElseIf CboStatus.Text = "Realizado" Then
                 Status = "1"
            End If
        End If
        CboStatusduplicata.ListIndex = Status
        If TDBGrid2.Columns("CodTipoPagto") <> "" Then
           For x = 0 To CboTipoPagto2.ListCount - 1
               If CboTipoPagto2.ItemData(x) = CInt(TDBGrid2.Columns("CodTipoPagto")) Then
                   CboTipoPagto2.ListIndex = x
               End If
           Next
        Else
           CboTipoPagto2.ListIndex = ""
        End If
            
        TxtDocPagto2.Text = FunNulo(TDBGrid2.Columns("Doc. Rec."))
        If TDBGrid2.Columns("Data Rec.") <> Null Or TDBGrid2.Columns("Data Rec.") <> "" Then
            DtpPagamento.Enabled = True
            DtpPagamento.Value = Format$(TDBGrid2.Columns("Data Rec."), "DD/MM/YY")
        End If

        CboCCorrente2.BoundText = TDBGrid2.Columns("CodConta")
        XVlDuplicata = CDbl(TxtValorDuplicata.Text)
        
        If CboStatus.Text = "Realizado" Then
            CboStatusduplicata.Enabled = False
            CboStatusduplicata.ListIndex = 1
        Else
            CboStatusduplicata.Enabled = True
        End If
    
        If TDBGrid2.Columns("CodStatus") = "R" Then
            DesabilitaRealizado "Duplicata", False
        Else
            DesabilitaRealizado "Duplicata", True
        End If
    End If
End Sub

Private Sub CmdAltItem_Click()
    DesabilitaBotoes
    GrdItensNota.Enabled = False
    
    PanItens.Visible = True
    PanItens.Enabled = True
    XLT_ITENS = "A"
    
    TxtQtdItem.Text = GrdItensNota.Columns("Qtd.").Text
    TxtDescricaoItem.Text = GrdItensNota.Columns("Descrição").Text
    TxtValorItem.Text = Format(CDbl(GrdItensNota.Columns("Valor")), "standard")
    
    DesabilitaBotoes
    TxtQtdItem.SetFocus
End Sub

Private Sub CmdConfirmaDesconto_Click()
    Dim XLT_SQL             As String
    Dim XLO_RECORDSET       As New ADODB.Recordset
    Dim XLT_SQL_DESC        As String
    Dim XLO_RECORDSET_DESC  As New ADODB.Recordset
    Dim XLO_DESCONTO        As Object

    
    If FunObrigatorioCBO(CboDescontos, "É necessário selecionar um desconto!") Then
        CboDescontos.SetFocus
        Exit Sub
    End If
    
    If FunObrigatorioTXT(TxtValorDesconto, "Valor do desconto é obrigatório e deve ser maior que zero!") Then
        TxtValorDesconto.SetFocus
        Exit Sub
    End If
    
    '*******Verificar se o Desconto/Imposto possui conta contábil***********
    XLT_SQL = "SELECT plco_cd_conta FROM plcDescontosImpostos " & _
              " WHERE desc_cd_desconto = " & CboDescontos.BoundText & _
              "   AND empr_cd_empresa = " & PCodEmpresa & ""
              
    SubQOpenRecordset XLO_DESCONTO, XLT_SQL, Estatico
    
    If Not XLO_DESCONTO.EOF Then
        If IsNull(XLO_DESCONTO!plco_cd_conta) Or XLO_DESCONTO!plco_cd_conta = "" Then
            MsgBox "O Desconto/Imposto não possui conta contábil.", vbCritical, "ATENÇÃO!"
            Exit Sub
        End If
    Else
        MsgBox "O Desconto/Imposto não possui conta contábil.", vbCritical, "ATENÇÃO!"
        Exit Sub
    End If
    
    XLO_DESCONTO.Close
    '*************************************************************************

    XLT_SQL = "SELECT * FROM ContratosFATS" & _
              " WHERE cofa_cd_Codigo = " & DatContrato.Recordset.Fields("cofa_cd_Codigo").Value & ""
              
    SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
    
    XLT_SQL_DESC = "SELECT * FROM DescontosImpostos" & _
                   " WHERE desc_cd_desconto = " & CboDescontos.BoundText & ""
                   
    SubQOpenRecordset XLO_RECORDSET_DESC, XLT_SQL_DESC, Estatico
    
    If XLO_RECORDSET_DESC!desc_tx_tipo = "PIS" And IsNull(XLO_RECORDSET!cofa_vl_Pis) Then
        MsgBox "Imposto selecionado não foi vinculado ao contrato!", vbInformation, "INFORMAÇÃO"
    ElseIf XLO_RECORDSET_DESC!desc_tx_tipo = "ISS" And Not IsNull(XLO_RECORDSET!cofa_vl_ISS) Then
        MsgBox "Imposto selecionado não foi vinculado ao contrato!", vbInformation, "INFORMAÇÃO"
    ElseIf XLO_RECORDSET_DESC!desc_tx_tipo = "INSS" And Not IsNull(XLO_RECORDSET!cofa_vl_INSS) Then
        MsgBox "Imposto selecionado não foi vinculado ao contrato!", vbInformation, "INFORMAÇÃO"
    ElseIf (XLO_RECORDSET_DESC!desc_tx_tipo = "COFI" Or XLO_RECORDSET_DESC!desc_tx_tipo = "COF") And Not IsNull(XLO_RECORDSET!cofa_vl_COFINS) Then
        MsgBox "Imposto selecionado não foi vinculado ao contrato!", vbInformation, "INFORMAÇÃO"
    ElseIf XLO_RECORDSET_DESC!desc_tx_tipo = "CSLL" And Not IsNull(XLO_RECORDSET!cofa_vl_CSLL) Then
        MsgBox "Imposto selecionado não foi vinculado ao contrato!", vbInformation, "INFORMAÇÃO"
    ElseIf XLO_RECORDSET_DESC!desc_tx_tipo = "CSRF" And Not IsNull(XLO_RECORDSET!cofa_vl_IRPJ) Then
        MsgBox "Imposto selecionado não foi vinculado ao contrato!", vbInformation, "INFORMAÇÃO"
    End If
    
    If (xcod = CboDescontos.BoundText) Then
        If XDesconto = "I" Then
           subInsereRegistroVetor Array(CboDescontos.Text, Format(DtpVencDesconto.Value, "dd/mm/yyyy"), TxtValorDesconto.Text, CboDescontos.BoundText, "", CDbl(TxtValorDesconto.Text) / CDbl(TxtValor.Text), TxtObservacaoDesconto.Text), Vetor1, TDBGrid1
        ElseIf XDesconto = "A" Then
            TDBGrid1.Columns("Descrição").Text = CboDescontos.Text
            TDBGrid1.Columns("Vencimento").Text = Format(DtpVencDesconto.Value, "dd/mm/yyyy")
            TDBGrid1.Columns("Valor").Text = TxtValorDesconto.Text
            TDBGrid1.Columns("codigo").Text = CboDescontos.BoundText
            TDBGrid1.Columns("Percentual").Text = CDbl(TxtValorDesconto.Text) / CDbl(TxtValor.Text)
            TDBGrid1.Columns("Observação").Text = TxtObservacaoDesconto.Text
            TDBGrid1.Update
        End If
    Else
        DatDescontosNF.Recordset.Bookmark = CboDescontos.SelectedItem
        If funExisteChave(1, Array(3), Array(CboDescontos.BoundText), Vetor1, TDBGrid1) Then
            MsgBox "Esse imposto já foi cadastrado", vbCritical, "ATENÇÃO!"
            If XDesconto = "I" Then
               CboDescontos.SetFocus
               CmdInsereDesconto_Click
            Else
                CboDescontos.SetFocus
                Exit Sub
            End If
        Else
            If XDesconto = "I" Then
                subInsereRegistroVetor Array(CboDescontos.Text, Format(DtpVencDesconto.Value, "dd/mm/yyyy"), TxtValorDesconto.Text, CboDescontos.BoundText, "", CDbl(TxtValorDesconto.Text) / CDbl(TxtValor.Text), TxtObservacaoDesconto.Text), Vetor1, TDBGrid1
            Else
                TDBGrid1.Columns("Descrição").Text = CboDescontos.Text
                TDBGrid1.Columns("Vencimento").Text = Format(DtpVencDesconto.Value, "dd/mm/yyyy")
                TDBGrid1.Columns("Valor").Text = TxtValorDesconto.Text
                TDBGrid1.Columns("codigo").Text = CboDescontos.BoundText
                TDBGrid1.Columns("Percentual").Text = CDbl(TxtValorDesconto.Text) / CDbl(TxtValor.Text)
                TDBGrid1.Columns("Observação").Text = TxtObservacaoDesconto.Text
                TDBGrid1.Update
            End If
        End If
    End If
    pandescontos.Visible = False
    pandescontos.Enabled = False
    
    If Vetor1(0, 0) <> Empty Then
       HabilitaBotoes
    Else
        CmdInsereDesconto.Enabled = True
    End If
    
    TDBGrid1.Enabled = True
   
    LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")

End Sub

Private Sub botao_conf_Click()

    Dim XLF_VALORNOTA As Double, XLF_VALORDISTRIB As Double
    Dim xValor

    'Função para verificar preenchimento dos campos obrigatórios
    If ChecarCampos Then Exit Sub
    
    If XDistribuicao = "A" Then
       XLF_VALORTOTALDISTRIBUICAO = XLF_VALORTOTALDISTRIBUICAO - CDbl(TxtVldistribuicao.Text)
    End If
    XLF_VALORNOTA = CDbl(LblValorNota.Caption)
    XLF_VALORDISTRIB = (XLF_VALORTOTALDISTRIBUICAO + CDbl(TxtVldistribuicao.Text))
    If CDbl(Format(((CDbl(LblValorNota.Caption) * 100) / 100), "##,##0.00")) < CDbl(Format((((XLF_VALORTOTALDISTRIBUICAO + CDbl(TxtVldistribuicao.Text)) * 100) / 100), "##,##0.00")) Then
    'If ((CDbl(LblValorNota.Caption) * 100) / 100) < (((XLF_VALORTOTALDISTRIBUICAO + CDbl(TxtVldistribuicao.Text)) * 100) / 100) Then
    'If Format(XLF_VALORNOTA, "STANDARD") < Format(XLF_VALORDISTRIB, "STANDARD") Then
        MsgBox "As distribuições excederam o valor total da Nota Fiscal", vbCritical, "ATENÇÃO"
        TxtVldistribuicao.SetFocus
        Exit Sub
    Else
        If (XPcr = MskPcr2.Text) And (xcc = MskConta2.Text) Then
            If XDistribuicao = "I" Then
                'InsereRegistroVetor Array(DatPcr.Recordset.Fields("cere_cd_pcr"), MskPcr2.Text, MskConta2.Text, TxtVldistribuicao.Text, (TxtPercDistribuicao.Text / 100)), Vetor3, TDBGrid3
                subInsereRegistroVetor Array(DatPcr.Recordset.Fields("cere_cd_pcr"), MskPcr2.Text, DatConta.Recordset.Fields("plco_cd_conta"), MskConta2.Text, TxtVldistribuicao.Text, 0, TxtVldistribuicao.Text, (TxtPercDistribuicao.Text / 100), CboIdentificador.BoundText, CboIdentificador.Text), Vetor3, TDBGrid3
            ElseIf XDistribuicao = "A" Then
                    TDBGrid3.Columns(0).Text = DatPcr.Recordset.Fields("cere_cd_pcr")
                    TDBGrid3.Columns(1).Text = MskPcr2.Text
                    TDBGrid3.Columns(2).Text = DatConta.Recordset.Fields("plco_cd_conta")
                    TDBGrid3.Columns(3).Text = MskConta2.Text
                    TDBGrid3.Columns(4).Text = TxtVldistribuicao.Text
                    TDBGrid3.Columns(6).Text = TxtVldistribuicao.Text - TDBGrid3.Columns("Devolução").Text
                    TDBGrid3.Columns(7).Text = (TxtPercDistribuicao.Text / 100)
                    TDBGrid3.Columns(8).Text = CboIdentificador.BoundText
                    TDBGrid3.Columns(9).Text = CboIdentificador.Text
                    TDBGrid3.Update
            End If
        Else
            If ExisteDistribuicao(2, Array(0, 2), Array(DatPcr.Recordset.Fields("cere_cd_pcr"), DatConta.Recordset.Fields("plco_cd_conta")), Vetor3, TDBGrid3) Then
               MsgBox "Distribuição já Cadastrada", vbCritical, "ATENÇÃO"
               If XDistribuicao = "I" Then
                  TxtVldistribuicao.SetFocus
                  CmdInsereDistribuicao_Click
               ElseIf XDistribuicao = "A" Then
                    XLF_VALORTOTALDISTRIBUICAO = XLF_VALORTOTALDISTRIBUICAO + CDbl(TxtVldistribuicao)
                    TabNotasFiscais.Enabled = True
                    Exit Sub
               End If
            Else
                If XDistribuicao = "I" Then
                   subInsereRegistroVetor Array(DatPcr.Recordset.Fields("cere_cd_pcr"), MskPcr2.Text, DatConta.Recordset.Fields("plco_cd_conta"), MskConta2.Text, TxtVldistribuicao.Text, 0, TxtVldistribuicao.Text, (TxtPercDistribuicao.Text / 100), CboIdentificador.BoundText, CboIdentificador.Text), Vetor3, TDBGrid3
                ElseIf XDistribuicao = "A" Then
                        TDBGrid3.Columns(0).Text = DatPcr.Recordset.Fields("cere_cd_pcr")
                        TDBGrid3.Columns(1).Text = MskPcr2.Text
                        TDBGrid3.Columns(2).Text = DatConta.Recordset.Fields("plco_cd_conta")
                        TDBGrid3.Columns(3).Text = MskConta2.Text
                        TDBGrid3.Columns(4).Text = TxtVldistribuicao.Text
                        TDBGrid3.Columns(6).Text = TxtVldistribuicao.Text - TDBGrid3.Columns("Devolução").Text
                        TDBGrid3.Columns(7).Text = (TxtPercDistribuicao.Text / 100)
                        TDBGrid3.Columns(8).Text = CboIdentificador.BoundText
                        TDBGrid3.Columns(9).Text = CboIdentificador.Text
                        TDBGrid3.Update
                End If
            End If
        End If
    End If
    PanDistribuicao.Enabled = False
    PanDistribuicao.Visible = False
    If Vetor3(0, 0) <> Empty Then
       HabilitaBotoes
       LblValorTotalDistrib.Caption = funSomaColuna(Vetor3, 4)
       XLF_VALORTOTALDISTRIBUICAO = CDbl(LblValorTotalDistrib.Caption)
    Else
        LblValorTotalDistrib.Caption = ""
        XLF_VALORTOTALDISTRIBUICAO = 0
        CmdInsereDistribuicao.Enabled = True
    End If
    
    TDBGrid3.Enabled = True
    
    If XInserir = "I" Or XDistribuido = "N" Then
        If LblValorNota.Caption = CDbl(LblValorTotalDistrib.Caption) Then
        'If LblValorNota.Caption = CDbl(LblValorTotalDistrib.Caption) Then
           XDistribuido = "S"
        Else
           XDistribuido = "N"
        End If
    End If
End Sub

Private Sub CmdConfirmaduplicata_Click()
    Dim XStatus As String
    Dim xValor As Double
    Dim xcod As String
    Dim XLI_ANO As Integer, XLI_MES As Integer, XLI_X As Integer
    Dim XLO_DESC As Object
    Dim XLT_DOCPAGREC As String 'Armazena o nº do DocPagRec

    On Error GoTo TrataErro

    'Função para verificar preenchimento dos campos obrigatórios
    If ChecarCampos Then Exit Sub
    Xdebcred = "C"
        
    'If XDuplicata = "A" Then
    '   XLF_VALORTOTALDUPLICATA = XLF_VALORTOTALDUPLICATA - XVlDuplicata
    'End If
    
    If XDuplicata = "I" Then
      XVlDuplicata = 0
    End If

    If (CDbl(LblValorLiquido1.Caption) + CDbl(TxtDevolucao.Text)) < (XLF_VALORTOTALDUPLICATA - XVlDuplicata + CDbl(TxtValorDuplicata.Text)) Then
        MsgBox "A soma das duplicatas excedeu o valor total da Nota Fiscal", vbCritical, "ATENÇÃO"
        TxtValorDuplicata.SetFocus
        'CmdInsereduplicata_Click
        Exit Sub
    Else
        If TxtDuplicata.Text = "" Then
            xcod = "U"
        Else
            xcod = TxtDuplicata.Text
        End If
            
        XLT_DOCPAGREC = TxtDocPagto2.Text
        If CboStatusduplicata.ListIndex = 0 Then 'Compromissado
           XStatus = "C"
        ElseIf CboStatusduplicata.ListIndex = 1 Then 'Realizado
            XStatus = "R"
            
            If XLT_DOCPAGREC = "" Then 'Se Realizado sem nºDoc Pagto. gerar um automático
                XLT_DOCPAGREC = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
            End If
            
            '***************CONTABILIDADE*******************
            'possui o módulo de contabilidade
            If XGB_PQUALICONT Then
                If funMesFechado(DtpPagamento.Value) <> "A" Then
                    MsgBox "Não é possível cadastrar/alterar a duplicata com a data de Pagamento informada, pois o mês contábil já foi fechado. " _
                        + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
                    Exit Sub
                End If
            End If
            '***********************************************
        End If

        If XDuplicata = "I" Then
            InsereRegistroVetorDupl Array(xcod, Format(DtpVencimento.Value, "dd/mm/yyyy"), TxtValorDuplicata.Text, 0, TxtValorDuplicata.Text, XStatus, CboStatusduplicata.Text, _
            CboTipoPagto2.ItemData(CboTipoPagto2.ListIndex), CboTipoPagto2.Text, XLT_DOCPAGREC, Format(DtpPagamento.Value, "dd/mm/yyyy"), CboCCorrente2.BoundText, CboCCorrente2.Text), Vetor2, TDBGrid2
            'CmdDuplMultiplas.Enabled = True
        ElseIf XDuplicata = "A" Then
            TDBGrid2.Columns("Código").Text = TxtDuplicata.Text
            TDBGrid2.Columns("Vencimento").Text = Format(DtpVencimento.Value, "dd/mm/yyyy")
            TDBGrid2.Columns("Valor").Text = TxtValorDuplicata.Text
            TDBGrid2.Columns("CodStatus").Text = XStatus
            TDBGrid2.Columns("Status").Text = CboStatusduplicata.Text
            TDBGrid2.Columns("CodTipoPagto").Text = CboTipoPagto2.ItemData(CboTipoPagto2.ListIndex)
            TDBGrid2.Columns("Tipo Rec.").Text = CboTipoPagto2.Text
            TDBGrid2.Columns("Doc. Rec.").Text = XLT_DOCPAGREC
            TDBGrid2.Columns("Data Rec.").Text = Format(DtpPagamento.Value, "dd/mm/yyyy")
            TDBGrid2.Columns("Valor Líquido").Text = TxtValorDuplicata.Text - TDBGrid2.Columns(3).Text
            TDBGrid2.Columns("CodConta").Text = CboCCorrente2.BoundText
            TDBGrid2.Columns("Conta Corrente (Empresa)").Text = CboCCorrente2.Text
            TDBGrid2.Update
        End If
        PnlCompDuplicata.Visible = False
        PnlCompDuplicata.Enabled = False
            
        If Vetor2(0, 0) <> Empty Then
            HabilitaBotoes
            LblValorTotal.Caption = funSomaColuna(Vetor2, 2)
            XLF_VALORTOTALDUPLICATA = CDbl(LblValorTotal.Caption)
        Else
            CmdInsereduplicata.Enabled = True
        End If
        TDBGrid2.Enabled = True
    End If
    
    If Vetor2.UpperBound(1) = 0 And EntrouDesc And XDuplicata = "I" And EntSaida = "S" Then
         TDBGrid1.MoveFirst
         For XLI_X = 0 To Vetor1.UpperBound(1)
            If Vetor1(XLI_X, 1) = Empty And Vetor1(XLI_X, 3) <> Empty Then
               SubQOpenRecordset XLO_DESC, "SELECT * FROM DescontosImpostos WHERE desc_cd_desconto=" & Vetor1(XLI_X, 3), "Estatico"
               If XLO_DESC!desc_tx_tipobase = "1" Or XLO_DESC!desc_tx_tipobase = "3" Then
                   XLI_ANO = Year(CDate(Vetor2(0, 1)))
                   XLI_MES = Month(CDate(Vetor2(0, 1)))
                   If XLI_MES = 12 Then
                       XLI_MES = 1
                   Else
                       XLI_MES = XLI_MES + 1
                   End If
                   'Vetor1(XLI_X, 2) = DateSerial(XLI_ANO, XLI_MES, XLO_DESC!desc_tx_DiaRecolhimento)
                   TDBGrid1.Columns("Vencimento").Text = DateSerial(XLI_ANO, XLI_MES, XLO_DESC!desc_tx_DiaRecolhimento)
               Else
                   'Vetor1(XLI_X, 2) = Vetor2(0, 1)
                   TDBGrid1.Columns("Vencimento").Text = Vetor2(0, 1)
               End If
               XLO_DESC.Close
            End If
            TDBGrid1.MoveNext
        Next
    End If
    
    '***************CONTABILIDADE*******************
    If Not IsNull(DtpPagamento) Then
        If Month(DtpPagamento.Value) = Month(DtpEntrada.Value) Then
            If XGI_QTDDIASPROVISAO <> 0 Then
                If ((DtpPagamento.Value - DtpEntrada.Value) >= XGI_QTDDIASPROVISAO) Then
                    XFB_PROVISIONA = True
                Else
                    XFB_PROVISIONA = False
                End If
            Else
                XFB_PROVISIONA = False
            End If
        Else
            XFB_PROVISIONA = True
        End If
    Else
        If Month(DtpVencimento.Value) = Month(DtpEntrada.Value) Then
            If XGI_QTDDIASPROVISAO <> 0 Then
                If ((DtpVencimento.Value - DtpEntrada.Value) >= XGI_QTDDIASPROVISAO) Then
                    XFB_PROVISIONA = True
                Else
                    XFB_PROVISIONA = False
                End If
            Else
                XFB_PROVISIONA = False
            End If
        Else
            XFB_PROVISIONA = True
        End If
    End If
    '***********************************************
ResumoDoErro:
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
'    Conexao.RollbackTrans
    Resume ResumoDoErro
End Sub

Private Sub CmdConfirmarImportacao_Click()

    Dim xmlDoc As New DOMDocument
    Dim objNodeList As IXMLDOMNodeList
    Dim objNode As IXMLDOMNode
    Dim objSubNodeList1 As IXMLDOMNodeList
    Dim objSubNodeList2 As IXMLDOMNodeList
    Dim objSubNodeList3 As IXMLDOMNodeList
    Dim objSubNodeList4 As IXMLDOMNodeList
    Dim objSubNode1 As IXMLDOMNode
    Dim objSubNode2 As IXMLDOMNode
    Dim objSubNode3 As IXMLDOMNode
    Dim objSubNode4 As IXMLDOMNode
    Dim objNoInterno As IXMLDOMNode
    Dim XVlDesconto As Double
    Dim ResForn As ADODB.Recordset
    Dim ValorPis As Double
    Dim ValorIss As Double
    Dim ValorCofins As Double
    Dim ValorCsll As Double
    Dim ValorInss As Double
    Dim ValorIr As Double
    Dim ValorNFS As Double
    Dim ValorNOTA As Double
    Dim IssRetido As String
    Dim Achou As Boolean
    Dim qtdItem As Double
    Dim descricaoItem As String
    Dim valorItem As Double
    Dim Agencia As String
    Dim Conta As String
    Dim Banco As String
        
    On Error GoTo TrataErro
    
    If CboOrigem.Text = "" Then
        MsgBox "Selecione a origem.", vbInformation, "INFORMAÇÃO"
        Exit Sub
    End If

    DlgAbrirFigura.DialogTitle = "Procurar arquivo XML " & "(" & CboOrigem.Text & ")"
    DlgAbrirFigura.InitDir = Rep_Documents()
    DlgAbrirFigura.Filter = "Arquivo XML(*.xml)*.xml"""

    DlgAbrirFigura.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
    DlgAbrirFigura.CancelError = False
    DlgAbrirFigura.ShowOpen
    
    ImportacaoXml = True

    If DlgAbrirFigura.FileName <> "" Then

        xmlDoc.async = False
    
        If xmlDoc.Load(DlgAbrirFigura.FileName) = False Then
            MsgBox "Ocorreu um erro ao ler o arquivo.", vbInformation
        Else
            CboStatus.Text = "Compromissado"
            XDuplicata = "I"
            CboHistorico.BoundText = 0
            CboHistorico.Text = ""
            
            If CboOrigem.Text = "LAURO DE FREITAS" Then
                
                'Identificador
                CboIdentificador2.BoundText = "2"
                
                Set objNodeList = xmlDoc.selectNodes("//CompNfse")
                For Each objNode In objNodeList
                
                    'Observação
                    Set objNoInterno = objNode.selectSingleNode("OutrasInformacoes")
                    TxtObservacao.Text = IIf(Not objNodeList Is Nothing, objNoInterno.Text, "")
                    
                    'Emissão
                    Set objNoInterno = objNode.selectSingleNode("DataEmissao")
                    DtpEmissao.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    
                    Set objSubNodeList1 = objNode.selectNodes("//Servico")
                        
                    For Each objSubNode1 In objSubNodeList1
                        
                        Set objSubNodeList2 = objSubNode1.selectNodes("//valores")
                        
                        For Each objSubNode2 In objSubNodeList2
                        
                            Set objNoInterno = objSubNode2.selectSingleNode("valorServicos")
                            ValorNFS = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            'Valor da Nota
                            TxtValor.Text = ValorNFS
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("valorPis")
                            ValorPis = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("valorInss")
                            ValorInss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("valorCsll")
                            ValorCsll = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("valorIr")
                            ValorIr = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("valorIss")
                            ValorIss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("valorCofins")
                            ValorCofins = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("issRetido")
                            IssRetido = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                            
                            'Descontos Impostos
                            SubQOpenRecordset ResForn, "SELECT DescontosImpostos.desc_cd_desconto, DescontosImpostos.desc_tx_descricao,DescontosImpostos.desc_tx_diarecolhimento,DescontosImpostos.desc_tx_tipobase, DescontosImpostos.desc_tx_fonte, DescontosImpostos.desc_vl_taxa, DescontosImpostos.desc_tx_tipo  FROM DescontosImpostos where descontosimpostos.desc_tx_fonte = 'S'", "Estatico"
                            If Not (ResForn.BOF And ResForn.EOF) Then
                                    ResForn.MoveFirst
                                   Do While Not ResForn.EOF
                                        
                                        If ResForn!desc_tx_descricao = "PIS" And ValorPis > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorPis, ResForn!desc_cd_desconto, "", ValorPis / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "ISS LAURO DE FREITAS" And ValorIss > 0 And IssRetido = "1" Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIss, ResForn!desc_cd_desconto, "", ValorIss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "IRRF" And ValorIr > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIr, ResForn!desc_cd_desconto, "", ValorIr / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "INSS" And ValorInss > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorInss, ResForn!desc_cd_desconto, "", ValorInss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "CONTRIBUIÇÃO SOCIAL" And ValorCsll > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCsll, ResForn!desc_cd_desconto, "", ValorCsll / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "COFINS" And ValorCofins > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCofins, ResForn!desc_cd_desconto, "", ValorCofins / ValorNFS, ""), Vetor1, TDBGrid1
                                        End If
                                        ResForn.MoveNext
                                        HabilitaBotoes
                                   Loop
                                   ResForn.Close
                                End If
                            LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
                        
                        Next objSubNode2
                        
                        Set objSubNode2 = objSubNode1.selectSingleNode("itemListaServico")
                        descricaoItem = IIf(Not objSubNode2 Is Nothing, objSubNode2.Text, "")
                        
                        Set objSubNode2 = objSubNode1.selectSingleNode("discriminacao")
                        descricaoItem = descricaoItem + vbCrLf + vbCrLf + IIf(Not objSubNode2 Is Nothing, objSubNode2.Text, "")
                        
                        'Item da nota
                        subInsereRegistroVetor Array(1, 1, descricaoItem, TxtValor.Text, (1 * CCur(TxtValor.Text))), Vetor5, GrdItensNota
                        LblTotalItens = Format(FunSomaItens, "standard")
                        
                        Next objSubNode1
                        
                        Set objSubNodeList1 = objNode.selectNodes("//TomadorServico//identificacaoTomador//cpfCnpj")
                                
                        For Each objSubNode2 In objSubNodeList1
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("Cnpj")
                            
                            'Fornecedor
                            DatFornecedor.Recordset.MoveFirst
                            Achou = False
                            While Not DatFornecedor.Recordset.EOF And Achou = False
                                If DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value = objNoInterno.Text Then
                                    CboFornecedor.BoundText = DatFornecedor.Recordset.Fields("focl_cd_forncli").Value
                                    Achou = True
                                End If
                                DatFornecedor.Recordset.MoveNext
                                
                            Wend
                            
                            'Apropriação
                            DatContrato.Recordset.MoveFirst
                            Achou = False

                            While Not DatContrato.Recordset.EOF And Achou = False
                            
                                If Replace(DatContrato.Recordset.Fields("cofa_tx_contrato").Value, ".", "") = Replace(Replace(Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "INST. CONT. JUR.") + 17), 1, 17)), ".", ""), Chr(10), "") Then
                                    CboContrato.BoundText = DatContrato.Recordset.Fields("cofa_cd_Codigo").Value
                                     If Not IsNull(DatContrato.Recordset.Fields("cere_cd_estruturado")) Then
                                        MskPcr.PromptInclude = False
                                        MskPcr.Text = DatContrato.Recordset.Fields("cere_cd_estruturado").Value
                                        MskPcr.PromptInclude = True
                                        MskPcr_LostFocus
                                    End If
                                    Achou = True
                                End If
                                
                                DatContrato.Recordset.MoveNext
                                
                            Wend
                            
                            Achou = False
                            
                            'Duplicata
                            Banco = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "Nº") + 1), 2, 3))
                            Agencia = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "AG") + 2), 1, 5))
                            Conta = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "C.C") + 3), 1, 6))
                            
                            DatContaCorrente.Recordset.MoveFirst
                            While Not DatContaCorrente.Recordset.EOF And Achou = False
                            
                                If DatContaCorrente.Recordset.Fields("banc_cd_codigo").Value = Banco And DatContaCorrente.Recordset.Fields("coco_cd_agencia").Value = Agencia And DatContaCorrente.Recordset.Fields("coco_tx_conta").Value = Conta Then
                                    TabNotasFiscais.Tab = 1
                                    PrepararInsercao
                                    CboCCorrente2.Text = DatContaCorrente.Recordset.Fields("DESCCOMBO").Value
                                    CboTipoPagto2.Text = "Crédito em Conta"
                                    CmdConfirmaduplicata_Click
                                    TabNotasFiscais.Tab = 0
                                    Achou = True
                                End If
                                DatContaCorrente.Recordset.MoveNext
                                
                            Wend
                            
                    Next objSubNode2
                
                Next objNode
        
            ElseIf CboOrigem.Text = "SALVADOR" Then
                
                'Identificador
                CboIdentificador2.BoundText = "1"
                
                Set objNodeList = xmlDoc.selectNodes("//ConsultarNfseResposta//ListaNfse//CompNfse//Nfse//InfNfse")
        
                For Each objNode In objNodeList
                
                    'Observação
                    Set objNoInterno = objNode.selectSingleNode("OutrasInformacoes")
                    TxtObservacao.Text = IIf(Not objNodeList Is Nothing, objNoInterno.Text, "")
                    
                    'Emissão
                    Set objNoInterno = objNode.selectSingleNode("DataEmissao")
                    DtpEmissao.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    
                    'Competência
                    Set objNoInterno = objNode.selectSingleNode("Competencia")
                    DtpEntrada.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))

                    Set objSubNodeList1 = objNode.selectNodes("//Servico")
                    
                    For Each objSubNode1 In objSubNodeList1

                        Set objSubNodeList2 = objSubNode1.selectNodes("//Valores")
                        
                        For Each objSubNode2 In objSubNodeList2
                                                                           
                            Set objNoInterno = objSubNode2.selectSingleNode("ValorServicos")
                            ValorNFS = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            'Valor da Nota
                            TxtValor.Text = Format(ValorNFS, "standard")
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("ValorPis")
                            ValorPis = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("ValorInss")
                            ValorInss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("ValorCsll")
                            ValorCsll = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("ValorIr")
                            ValorIr = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            ' - Alterado por Paulo Sérgio GArcia,
                            'Set objNoInterno = objSubNode2.selectSingleNode("ValorIssRetido")
                            Set objNoInterno = objSubNode2.selectSingleNode("ValorIss")
                            ValorIss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("ValorCofins")
                            ValorCofins = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("IssRetido")
                            IssRetido = objNoInterno.Text
                            
                            'Descontos Impostos
                            SubQOpenRecordset ResForn, "SELECT DescontosImpostos.desc_cd_desconto, DescontosImpostos.desc_tx_descricao,DescontosImpostos.desc_tx_diarecolhimento,DescontosImpostos.desc_tx_tipobase, DescontosImpostos.desc_tx_fonte, DescontosImpostos.desc_vl_taxa, DescontosImpostos.desc_tx_tipo  FROM DescontosImpostos where descontosimpostos.desc_tx_fonte = 'S'", "Estatico"
                            If Not (ResForn.BOF And ResForn.EOF) Then
                            
                                
                                ResForn.MoveFirst
                                Do While Not ResForn.EOF
                                    
                                    If ResForn!desc_tx_descricao = "PIS" And ValorPis > 0 Then
                                        subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorPis, ResForn!desc_cd_desconto, "", ValorPis / ValorNFS, ""), Vetor1, TDBGrid1
                                    ElseIf ResForn!desc_tx_descricao = "ISS SALVADOR" And ValorIss > 0 And IssRetido = "1" Then
                                        subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIss, ResForn!desc_cd_desconto, "", ValorIss / ValorNFS, ""), Vetor1, TDBGrid1
                                    ElseIf ResForn!desc_tx_descricao = "IRRF" And ValorIr > 0 Then
                                        subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIr, ResForn!desc_cd_desconto, "", ValorIr / ValorNFS, ""), Vetor1, TDBGrid1
                                    ElseIf ResForn!desc_tx_descricao = "INSS" And ValorInss > 0 Then
                                        subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorInss, ResForn!desc_cd_desconto, "", ValorInss / ValorNFS, ""), Vetor1, TDBGrid1
                                    ElseIf ResForn!desc_tx_descricao = "CONTRIBUIÇÃO SOCIAL" And ValorCsll > 0 Then
                                         subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCsll, ResForn!desc_cd_desconto, "", ValorCsll / ValorNFS, ""), Vetor1, TDBGrid1
                                    ElseIf ResForn!desc_tx_descricao = "COFINS" And ValorCofins > 0 Then
                                         subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCofins, ResForn!desc_cd_desconto, "", ValorCofins / ValorNFS, ""), Vetor1, TDBGrid1
                                    End If
                                    
                                    ResForn.MoveNext
                                    HabilitaBotoes
                                    
                                Loop
                               
                                ResForn.Close
                               
                            End If
                            
                            LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
                    
                        Next objSubNode2
                            
                        Set objNoInterno = objSubNode1.selectSingleNode("Discriminacao")
                        descricaoItem = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                        
                        'Item da nota
                        subInsereRegistroVetor Array(1, 1, descricaoItem, TxtValor.Text, (1 * CCur(TxtValor.Text))), Vetor5, GrdItensNota
                        LblTotalItens = Format(FunSomaItens, "standard")
        
                    Next objSubNode1

                    Set objSubNodeList1 = objNode.selectNodes("//TomadorServico//IdentificacaoTomador//CpfCnpj")

                    For Each objSubNode1 In objSubNodeList1
    
                        Set objNoInterno = objSubNode1.selectSingleNode("Cnpj")
                        
                        'Fornecedor
                        DatFornecedor.Recordset.MoveFirst
                        Achou = False
                        
                        While Not DatFornecedor.Recordset.EOF And Achou = False
                        
                            ' Alterado para resolver situação em que o CNPJ vem editado
                            'If Replace(Replace(Replace(DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value, ".", ""), "/", ""), "-", "") = objNoInterno.Text Then
                            If Replace(Replace(Replace(DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value, ".", ""), "/", ""), "-", "") = Replace(Replace(Replace(objNoInterno.Text, ".", ""), "/", ""), "-", "") Then
                                CboFornecedor.BoundText = DatFornecedor.Recordset.Fields("focl_cd_forncli").Value
                                Achou = True
                            End If
                            
                            DatFornecedor.Recordset.MoveNext
                        
                        Wend
    
                     Next objSubNode1
    
                     Achou = False
    
                     'Duplicata
                     Banco = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, ", Nº") + 3), 2, 3))
                     Agencia = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, ", AG") + 4), 2, 4))
                     Conta = Mid(Trim(Mid(descricaoItem, InStr(1, descricaoItem, "C.C") + 4)), 1, 5)
    
                     DatContaCorrente.Recordset.MoveFirst
                      While Not DatContaCorrente.Recordset.EOF And Achou = False
    
                         If DatContaCorrente.Recordset.Fields("banc_cd_codigo").Value = Banco And DatContaCorrente.Recordset.Fields("coco_cd_agencia").Value = Agencia And DatContaCorrente.Recordset.Fields("coco_tx_conta").Value = Conta Then
                             TabNotasFiscais.Tab = 1
                             PrepararInsercao
                             CboCCorrente2.Text = DatContaCorrente.Recordset.Fields("DESCCOMBO").Value
                             CboTipoPagto2.Text = "Crédito em Conta"
                             CmdConfirmaduplicata_Click
                             TabNotasFiscais.Tab = 0
                             Achou = True
                         End If
    
                         DatContaCorrente.Recordset.MoveNext
    
                     Wend
                     
                     'Apropriação
                     If Not DatContrato.Recordset.EOF Then
                         DatContrato.Recordset.MoveFirst
                     End If
    
                     Achou = False
    
                     While Not DatContrato.Recordset.EOF And Achou = False
    
                         If Replace(DatContrato.Recordset.Fields("cofa_tx_contrato").Value, ".", "") = Replace(Replace(Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "INST. CONTRATUAL: ") + 17), 1, 18)), ".", ""), Chr(10), "") Then
                             CboContrato.BoundText = DatContrato.Recordset.Fields("cofa_cd_Codigo").Value
                              If Not IsNull(DatContrato.Recordset.Fields("cere_cd_estruturado")) Then
                                 MskPcr.PromptInclude = False
                                 MskPcr.Text = DatContrato.Recordset.Fields("cere_cd_estruturado").Value
                                 MskPcr.PromptInclude = True
                                 MskPcr_LostFocus
                             End If
                             Achou = True
                         End If
    
                         DatContrato.Recordset.MoveNext
    
                    Wend

                Next objNode
            
            ElseIf CboOrigem.Text = "SAQUAREMA" Then
            
                'Identificador
                CboIdentificador2.BoundText = "33"

                Set objNodeList = xmlDoc.selectNodes("//CompNfse/Nfse")
                
                
                    
                For Each objNode In objNodeList
                
                   
                    'Emissão
                    Set objNoInterno = objNode.selectSingleNode("//DataEmissao")
                    DtpEmissao.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    
                    'Observação
                    Set objNoInterno = objNode.selectSingleNode("//OutrasInformacoes")
                    TxtObservacao.Text = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                    

                    Set objSubNodeList1 = objNode.selectNodes("//DeclaracaoPrestacaoServico//InfDeclaracaoPrestacaoServico")
                    
                    For Each objSubNode1 In objSubNodeList1
                    
                        Set objNoInterno = objSubNode1.selectSingleNode("//Competencia")
                        DtpEntrada.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objSubNode1.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                        
                        Set objSubNodeList2 = objSubNode1.selectNodes("//Servico")
                        
                        For Each objSubNode2 In objSubNodeList2
                        
                            Set objNoInterno = objSubNode2.selectSingleNode("IssRetido")
                            IssRetido = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                        
                            Set objSubNodeList3 = objSubNode2.selectNodes("//Valores")
                    
                            For Each objSubNode3 In objSubNodeList3
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorServicos")
                                ValorNFS = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                'Valor da Nota
                                TxtValor.Text = Format(ValorNFS, "standard")
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorPis")
                                ValorPis = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorInss")
                                ValorInss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorCsll")
                                ValorCsll = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorIr")
                                ValorIr = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorIss")
                                ValorIss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorCofins")
                                ValorCofins = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                'Descontos Impostos
                                SubQOpenRecordset ResForn, "SELECT DescontosImpostos.desc_cd_desconto, DescontosImpostos.desc_tx_descricao,DescontosImpostos.desc_tx_diarecolhimento,DescontosImpostos.desc_tx_tipobase, DescontosImpostos.desc_tx_fonte, DescontosImpostos.desc_vl_taxa, DescontosImpostos.desc_tx_tipo  FROM DescontosImpostos where descontosimpostos.desc_tx_fonte = 'S'", "Estatico"
                                If Not (ResForn.BOF And ResForn.EOF) Then
                                    ResForn.MoveFirst
                                   Do While Not ResForn.EOF
                                        
                                        If ResForn!desc_tx_descricao = "PIS" And ValorPis > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorPis, ResForn!desc_cd_desconto, "", ValorPis / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "ISS SAQUAREMA" And ValorIss > 0 And IssRetido = "1" Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIss, ResForn!desc_cd_desconto, "", ValorIss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "IRRF" And ValorIr > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIr, ResForn!desc_cd_desconto, "", ValorIr / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "INSS" And ValorInss > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorInss, ResForn!desc_cd_desconto, "", ValorInss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "CONTRIBUIÇÃO SOCIAL" And ValorCsll > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCsll, ResForn!desc_cd_desconto, "", ValorCsll / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "COFINS" And ValorCofins > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCofins, ResForn!desc_cd_desconto, "", ValorCofins / ValorNFS, ""), Vetor1, TDBGrid1
                                        End If
                                        ResForn.MoveNext
                                        HabilitaBotoes
                                   Loop
                                   ResForn.Close
                                End If
                                LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
                        
                            Next objSubNode3
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("Discriminacao")
                            descricaoItem = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
            
                            'Item da Nota
                            subInsereRegistroVetor Array(1, 1, descricaoItem, TxtValor.Text, (1 * CCur(TxtValor.Text))), Vetor5, GrdItensNota
                            LblTotalItens = Format(FunSomaItens, "standard")
                    
                        Next objSubNode2

                        Set objSubNodeList2 = objSubNode1.selectNodes("//Tomador//IdentificacaoTomador//CpfCnpj")

                        For Each objSubNode2 In objSubNodeList2

                            Set objNoInterno = objSubNode2.selectSingleNode("Cnpj")
                            
                            'Fornecedor
                            DatFornecedor.Recordset.MoveFirst
'                            Achou = False
                                While Not DatFornecedor.Recordset.EOF And Achou = False

                                    If Replace(Replace(Replace(DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value, ".", ""), "/", ""), "-", "") = objNoInterno.Text Then
                                        CboFornecedor.BoundText = DatFornecedor.Recordset.Fields("focl_cd_forncli").Value
                                        Achou = True
'                                    End If
                                    
                                    Else
                                    DatFornecedor.Recordset.MoveNext
                                    End If

                                Wend

                        Next objSubNode2
                            
                        Achou = False

                        'Duplicata
                        Banco = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "Nº") + 1), 2, 4))
                        Agencia = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "AG.") + 2), 2, 5))
                        Conta = Mid(Trim(Mid(descricaoItem, InStr(1, descricaoItem, "C.C") + 4)), 1, 5)
                        
                        DatContaCorrente.Recordset.MoveFirst
                         While Not DatContaCorrente.Recordset.EOF And Achou = False
                        
                            If DatContaCorrente.Recordset.Fields("banc_cd_codigo").Value = Banco And DatContaCorrente.Recordset.Fields("coco_cd_agencia").Value = Agencia And DatContaCorrente.Recordset.Fields("coco_tx_conta").Value = Conta Then
                                TabNotasFiscais.Tab = 1
                                PrepararInsercao
                                CboCCorrente2.Text = DatContaCorrente.Recordset.Fields("DESCCOMBO").Value
                                CboTipoPagto2.Text = "Crédito em Conta"
                                CmdConfirmaduplicata_Click
                                TabNotasFiscais.Tab = 0
                                Achou = True
                            End If
                            
                            DatContaCorrente.Recordset.MoveNext
                            
                        Wend
                        
                        'Apropriação
                        If Not DatContrato.Recordset.EOF Then
                            DatContrato.Recordset.MoveFirst
                        End If
                        
                        Achou = False

                        While Not DatContrato.Recordset.EOF And Achou = False

                            If Replace(DatContrato.Recordset.Fields("cofa_tx_contrato").Value, ".", "") = Replace(Replace(Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "INST. CONTRATUAL:") + 18), 1, 17)), ".", ""), Chr(10), "") Then
                                CboContrato.BoundText = DatContrato.Recordset.Fields("cofa_cd_Codigo").Value
                                If Not IsNull(DatContrato.Recordset.Fields("cere_cd_estruturado")) Then
                                    MskPcr.PromptInclude = False
                                    MskPcr.Text = DatContrato.Recordset.Fields("cere_cd_estruturado").Value
                                    MskPcr.PromptInclude = True
                                    MskPcr_LostFocus
                                End If
                                Achou = True
                            End If

                            DatContrato.Recordset.MoveNext

                        Wend

                    Next objSubNode1

                Next objNode
                    
            ElseIf CboOrigem.Text = "ITABORAÍ" Then
                    
                'Identificador
                CboIdentificador2.BoundText = "4"
                
                Set objNodeList = xmlDoc.selectNodes("//ns2:NFSE//ns2:Nfse")
            
                For Each objNode In objNodeList
                    
                    'Emissão
                    Set objNoInterno = objNode.selectSingleNode("ns3:DataEmissao")
                    DtpEmissao.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    
                    'Competência
                    Set objNoInterno = objNode.selectSingleNode("ns3:Competencia")
                    DtpEntrada.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))

                    Set objSubNodeList1 = objNode.selectNodes("//ns3:Servico")
                    
                    For Each objSubNode1 In objSubNodeList1

                        Set objSubNodeList2 = objSubNode1.selectNodes("//ns3:Valores")
                        
                        For Each objSubNode2 In objSubNodeList2
                                                                  
                            Set objNoInterno = objSubNode2.selectSingleNode("ns3:ValorServicos")
                            ValorNFS = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            'Valor da Nota
                            TxtValor.Text = Format(ValorNFS, "standard")
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("ns3:ValorPis")
                            ValorPis = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("ns3:ValorCsll")
                            ValorCsll = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("ns3:ValorIr")
                            ValorIr = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("ns3:ValorIss")
                            ValorIss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("ns3:ValorCofins")
                            ValorCofins = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                            
                            Set objNoInterno = objSubNode2.selectSingleNode("ns3:IssRetido")
                            IssRetido = objNoInterno.Text
                            
                            'Descontos Impostos
                            SubQOpenRecordset ResForn, "SELECT DescontosImpostos.desc_cd_desconto, DescontosImpostos.desc_tx_descricao,DescontosImpostos.desc_tx_diarecolhimento,DescontosImpostos.desc_tx_tipobase, DescontosImpostos.desc_tx_fonte, DescontosImpostos.desc_vl_taxa, DescontosImpostos.desc_tx_tipo  FROM DescontosImpostos where descontosimpostos.desc_tx_fonte = 'S'", "Estatico"
                            If Not (ResForn.BOF And ResForn.EOF) Then
                                    ResForn.MoveFirst
                                   Do While Not ResForn.EOF
                                        
                                        If ResForn!desc_tx_descricao = "PIS" And ValorPis > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorPis, ResForn!desc_cd_desconto, "", ValorPis / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "ISS ITABORAI" And ValorIss > 0 And IssRetido = "1" Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIss, ResForn!desc_cd_desconto, "", ValorIss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "IRRF" And ValorIr > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIr, ResForn!desc_cd_desconto, "", ValorIr / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "INSS" And ValorInss > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorInss, ResForn!desc_cd_desconto, "", ValorInss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "CONTRIBUIÇÃO SOCIAL" And ValorCsll > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCsll, ResForn!desc_cd_desconto, "", ValorCsll / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "COFINS" And ValorCofins > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCofins, ResForn!desc_cd_desconto, "", ValorCofins / ValorNFS, ""), Vetor1, TDBGrid1
                                        End If
                                        ResForn.MoveNext
                                        HabilitaBotoes
                                   Loop
                                   ResForn.Close
                                End If
                            LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
                    
                        Next objSubNode2
                            
                        Set objNoInterno = objSubNode1.selectSingleNode("ns3:Discriminacao")
                        descricaoItem = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                        
                        'Item da Nota
                        subInsereRegistroVetor Array(1, 1, descricaoItem, TxtValor.Text, (1 * CCur(TxtValor.Text))), Vetor5, GrdItensNota
                        LblTotalItens = Format(FunSomaItens, "standard")
        
                    Next objSubNode1

                    Set objSubNodeList1 = objNode.selectNodes("//ns3:TomadorServico//ns3:IdentificacaoTomador//ns3:CpfCnpj")

                    For Each objSubNode2 In objSubNodeList1

                         Set objNoInterno = objSubNode2.selectSingleNode("ns3:Cnpj")
                         
                         'Fornecedor
                         DatFornecedor.Recordset.MoveFirst
                         Achou = False

                         While Not DatFornecedor.Recordset.EOF And Achou = False

                             If Replace(Replace(Replace(DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value, ".", ""), "/", ""), "-", "") = objNoInterno.Text Then
                                 CboFornecedor.BoundText = DatFornecedor.Recordset.Fields("focl_cd_forncli").Value
                                 Achou = True
                             End If

                             DatFornecedor.Recordset.MoveNext

                         Wend

                     Next objSubNode2

                     Achou = False

                     'Duplicata
                     Banco = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, ", Nº") + 3), 2, 4))
                     Agencia = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, ", AG.") + 5), 2, 4))
                     Conta = Mid(Trim(Mid(descricaoItem, InStr(1, descricaoItem, "C.C") + 4)), 1, 5)

                     DatContaCorrente.Recordset.MoveFirst
                      While Not DatContaCorrente.Recordset.EOF And Achou = False

                         If DatContaCorrente.Recordset.Fields("banc_cd_codigo").Value = Banco And DatContaCorrente.Recordset.Fields("coco_cd_agencia").Value = Agencia And DatContaCorrente.Recordset.Fields("coco_tx_conta").Value = Conta Then
                             TabNotasFiscais.Tab = 1
                             PrepararInsercao
                             CboCCorrente2.Text = DatContaCorrente.Recordset.Fields("DESCCOMBO").Value
                             CboTipoPagto2.Text = "Crédito em Conta"
                             CmdConfirmaduplicata_Click
                             TabNotasFiscais.Tab = 0
                             Achou = True
                         End If

                         DatContaCorrente.Recordset.MoveNext

                     Wend
                     
                     'Apropriação
                     If Not DatContrato.Recordset.EOF Then
                         DatContrato.Recordset.MoveFirst
                     End If

                     Achou = False
                     
                     While Not DatContrato.Recordset.EOF And Achou = False

                         If Replace(DatContrato.Recordset.Fields("cofa_tx_contrato"), ".", "") = Replace(Replace(Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "INST. CONTRATUAL JURÍDICO: ") + 27), 1, 18)), Chr(10), ""), ".", "") Then
                             CboContrato.BoundText = DatContrato.Recordset.Fields("cofa_cd_Codigo").Value
                             If Not IsNull(DatContrato.Recordset.Fields("cere_cd_estruturado")) Then
                                 MskPcr.PromptInclude = False
                                 MskPcr.Text = DatContrato.Recordset.Fields("cere_cd_estruturado").Value
                                 MskPcr.PromptInclude = True
                                 MskPcr_LostFocus
                             End If
                             Achou = True
                         End If

                         DatContrato.Recordset.MoveNext

                    Wend

                Next objNode
            
            'End If
    
        'End If
              
         ElseIf CboOrigem.Text = "IPOJUCA" Then
         
         'Identificador
                CboIdentificador2.BoundText = "5"
                
                Set objNodeList = xmlDoc.selectNodes("//NFSE/NOTA")
                For Each objNode In objNodeList
                
                    'Observação
                    Set objNoInterno = objNode.selectSingleNode("OBSSERVICO")
                    
                    descricaoItem = HTMLDecode(IIf(Not objNodeList Is Nothing, objNoInterno.Text, ""))
                    TxtObservacao.Text = descricaoItem
                    
                    
                    
                    'Emissão
                    Set objNoInterno = objNode.selectSingleNode("DATA")
                    DtpEmissao.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    
                    Set objNoInterno = objNode.selectSingleNode("VALORTOTALSERVICOS")
                    ValorNFS = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                    
                        'Valor da Nota
                        
                    Set objNoInterno = objNode.selectSingleNode("PIS")
                    ValorPis = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                    
                    Set objNoInterno = objNode.selectSingleNode("INSS")
                    ValorInss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                    
                    Set objNoInterno = objNode.selectSingleNode("CSLL")
                    ValorCsll = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                    
                    Set objNoInterno = objNode.selectSingleNode("IR")
                    ValorIr = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                    
                    Set objNoInterno = objNode.selectSingleNode("COFINS")
                    ValorCofins = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                    
                    'Descontos Impostos
                    SubQOpenRecordset ResForn, "SELECT DescontosImpostos.desc_cd_desconto, DescontosImpostos.desc_tx_descricao,DescontosImpostos.desc_tx_diarecolhimento,DescontosImpostos.desc_tx_tipobase, DescontosImpostos.desc_tx_fonte, DescontosImpostos.desc_vl_taxa, DescontosImpostos.desc_tx_tipo  FROM DescontosImpostos where descontosimpostos.desc_tx_fonte = 'S'", "Estatico"
                    If Not (ResForn.BOF And ResForn.EOF) Then
                                    ResForn.MoveFirst
                                   Do While Not ResForn.EOF
                                        
                                        If ResForn!desc_tx_descricao = "PIS" And ValorPis > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorPis, ResForn!desc_cd_desconto, "", ValorPis / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "ISS IPOJUCA" And ValorIss > 0 And IssRetido = "1" Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIss, ResForn!desc_cd_desconto, "", ValorIss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "IRRF" And ValorIr > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIr, ResForn!desc_cd_desconto, "", ValorIr / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "INSS" And ValorInss > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorInss, ResForn!desc_cd_desconto, "", ValorInss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "CONTRIBUIÇÃO SOCIAL" And ValorCsll > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCsll, ResForn!desc_cd_desconto, "", ValorCsll / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "COFINS" And ValorCofins > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCofins, ResForn!desc_cd_desconto, "", ValorCofins / ValorNFS, ""), Vetor1, TDBGrid1
                                        End If
                                        ResForn.MoveNext
                                        HabilitaBotoes
                                   Loop
                                   ResForn.Close
                                End If
               
                    Set objNoInterno = objNode.selectSingleNode("TOMCPFCNPJ")
                             
                    'Fornecedor
                    DatFornecedor.Recordset.MoveFirst
                    Achou = False
                    While Not DatFornecedor.Recordset.EOF And Achou = False
                        If Replace(Replace(Replace(DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value, ".", ""), "/", ""), "-", "") = objNoInterno.Text Then
                            CboFornecedor.BoundText = DatFornecedor.Recordset.Fields("focl_cd_forncli").Value
                            Achou = True
                        End If
                        DatFornecedor.Recordset.MoveNext
                     
                     Wend
                
                    'Apropriação
                    DatContrato.Recordset.MoveFirst
                    Achou = False
        
                    While Not DatContrato.Recordset.EOF And Achou = False
    
                        If Replace(DatContrato.Recordset.Fields("cofa_tx_contrato").Value, ".", "") = Replace(Replace(Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "INST. CONTRATUAL:") + 18), 1, 17)), ".", ""), Chr(10), "") Then
                            CboContrato.BoundText = DatContrato.Recordset.Fields("cofa_cd_Codigo").Value
                             If Not IsNull(DatContrato.Recordset.Fields("cere_cd_estruturado")) Then
                                MskPcr.PromptInclude = False
                                MskPcr.Text = DatContrato.Recordset.Fields("cere_cd_estruturado").Value
                                MskPcr.PromptInclude = True
                                MskPcr_LostFocus
                            End If
                            Achou = True
                        End If

                            DatContrato.Recordset.MoveNext

                    Wend
                        
                    Achou = False
                            
                    Set objSubNodeList1 = objNode.selectNodes("//SERVICOS/SERVICO")

                    For Each objSubNode2 In objSubNodeList1

                        Set objNoInterno = objSubNode2.selectSingleNode("CODIGO")
                        TxtSerie.Text = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)

                        Set objNoInterno = objSubNode2.selectSingleNode("DESCRICAO")
                        TxtDescricaoItem.Text = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")

                        Set objNoInterno = objSubNode2.selectSingleNode("QUANTIDADE")
                        TxtQtdItem.Text = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")

                        Set objNoInterno = objSubNode2.selectSingleNode("DESCONTO")
                        TxtValorDesconto.Text = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")

                        Set objNoInterno = objSubNode2.selectSingleNode("VALOR")
                        TxtValor.Text = IIf(Not objNoInterno Is Nothing, Format$(CDbl(Replace(objNoInterno.Text, ".", ",")), "standard"), "")
                        
                        'Item da Nota
                        subInsereRegistroVetor Array(1, 1, TxtDescricaoItem.Text, TxtValor.Text, (1 * CCur(TxtValor.Text))), Vetor5, GrdItensNota
                        LblTotalItens = Format(FunSomaItens, "standard")
                        
                        LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")

                   Next objSubNode2
                   
                    'Duplicata
                    Banco = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "Nº ") + 1), 3, 3))
                    Agencia = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "AG") + 3), 1, 5))
                    Conta = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "C.C") + 3), 1, 6))
                    

                    DatContaCorrente.Recordset.MoveFirst
                    While Not DatContaCorrente.Recordset.EOF And Achou = False

                        If DatContaCorrente.Recordset.Fields("banc_cd_codigo").Value = Banco And DatContaCorrente.Recordset.Fields("coco_cd_agencia").Value = Agencia And DatContaCorrente.Recordset.Fields("coco_tx_conta").Value = Conta Then
                            TabNotasFiscais.Tab = 1
                            PrepararInsercao
                            CboCCorrente2.Text = DatContaCorrente.Recordset.Fields("DESCCOMBO").Value
                            CboTipoPagto2.Text = "Crédito em Conta"
                            CmdConfirmaduplicata_Click
                            TabNotasFiscais.Tab = 0
                            Achou = True
                        End If
                        DatContaCorrente.Recordset.MoveNext
                        
                        Wend

            Next objNode
            
            ElseIf CboOrigem.Text = "ANGRA DOS REIS" Then
            
                'Identificador
                CboIdentificador2.BoundText = "6"

                Set objNodeList = xmlDoc.selectNodes("//ConsultarNfseResposta/ListaNfse/CompNfse/Nfse")
                
                
                    
                For Each objNode In objNodeList
                
                   
                    'Emissão
                    Set objNoInterno = objNode.selectSingleNode("//DataEmissao")
                    DtpEmissao.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    
                    'Observação
                    'Set objNoInterno = objNode.selectSingleNode("//OutrasInformacoes")
                    'TxtObservacao.Text = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                    
                     Set objNoInterno = objNode.selectSingleNode("//Competencia")
                        DtpEntrada.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    

                    Set objSubNodeList1 = objNode.selectNodes("//Servico")
                    
                    For Each objSubNode1 In objSubNodeList1
                    
                       
                        
                        Set objSubNodeList2 = objSubNode1.selectNodes("//Servico/Valores")
                        
                        For Each objSubNode2 In objSubNodeList2
                        
                            Set objNoInterno = objSubNode2.selectSingleNode("IssRetido")
                            IssRetido = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                        
                            Set objSubNodeList3 = objSubNode2.selectNodes("//Valores")
                    
                            For Each objSubNode3 In objSubNodeList3
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorServicos")
                                ValorNFS = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                'Valor da Nota
                                TxtValor.Text = Format(ValorNFS, "standard")
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorPis")
                                ValorPis = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                'Set objNoInterno = objSubNode3.selectSingleNode("ValorInss")
                                'ValorInss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorCsll")
                                ValorCsll = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorIr")
                                ValorIr = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorIss")
                                ValorIss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorCofins")
                                ValorCofins = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                Set ResForn = New ADODB.Recordset
                                
                                
                                'Descontos Impostos
                                SubQOpenRecordset ResForn, "SELECT DescontosImpostos.desc_cd_desconto, DescontosImpostos.desc_tx_descricao,DescontosImpostos.desc_tx_diarecolhimento,DescontosImpostos.desc_tx_tipobase, DescontosImpostos.desc_tx_fonte, DescontosImpostos.desc_vl_taxa, DescontosImpostos.desc_tx_tipo  FROM DescontosImpostos where descontosimpostos.desc_tx_fonte = 'S'", "Estatico"
                                If Not (ResForn.BOF And ResForn.EOF) Then
                                    ResForn.MoveFirst
                                   Do While Not ResForn.EOF
                                        
                                        If ResForn!desc_tx_descricao = "PIS" And ValorPis > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorPis, ResForn!desc_cd_desconto, "", ValorPis / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "ISS ANGRA DOS REIS" And ValorIss > 0 And IssRetido = "1" Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIss, ResForn!desc_cd_desconto, "", ValorIss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "IRRF" And ValorIr > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIr, ResForn!desc_cd_desconto, "", ValorIr / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "INSS" And ValorInss > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorInss, ResForn!desc_cd_desconto, "", ValorInss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "CONTRIBUIÇÃO SOCIAL" And ValorCsll > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCsll, ResForn!desc_cd_desconto, "", ValorCsll / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "COFINS" And ValorCofins > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCofins, ResForn!desc_cd_desconto, "", ValorCofins / ValorNFS, ""), Vetor1, TDBGrid1
                                        End If
                                        ResForn.MoveNext
                                        HabilitaBotoes
                                   Loop
                                   ResForn.Close
                                End If
                                LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
                        
                            Next objSubNode3
                            
                            Set objSubNodeList3 = objSubNode2.selectNodes("//Servico/Valores")
                            

                            'Item da Nota
                            subInsereRegistroVetor Array(1, 1, descricaoItem, TxtValor.Text, (1 * CCur(TxtValor.Text))), Vetor5, GrdItensNota
                            LblTotalItens = Format(FunSomaItens, "standard")
                    
                        Next objSubNode2

                        Set objNoInterno = objSubNode1.selectSingleNode("//Servico/Discriminacao")
                        descricaoItem = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                            
                        Set objSubNodeList2 = objSubNode1.selectNodes("//TomadorServico//IdentificacaoTomador//CpfCnpj")

                        For Each objSubNode2 In objSubNodeList2

                            Set objNoInterno = objSubNode2.selectSingleNode("Cnpj")
                            
                            'Fornecedor
                            DatFornecedor.Recordset.MoveFirst
                            Achou = False
                                While Not DatFornecedor.Recordset.EOF And Achou = False

                                    If Replace(Replace(Replace(DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value, ".", ""), "/", ""), "-", "") = objNoInterno.Text Then
                                        CboFornecedor.BoundText = DatFornecedor.Recordset.Fields("focl_cd_forncli").Value
                                        Achou = True
                                    End If

                                    DatFornecedor.Recordset.MoveNext

                                Wend

                        Next objSubNode2
                        
                        If Not (Achou = True) Then
                        MsgBox "A operação será interrompida. O fornecedor não foi encontrado.", vbCritical, "ATENÇÃO"
                        cmdNovo_Click
                        Exit Sub
                        
                        End If
                        
                            
                        Achou = False

                        'Duplicata
                        Banco = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "Nº") + 1), 2, 4))
                        Agencia = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "AG.") + 2), 2, 5))
                        Conta = Mid(Trim(Mid(descricaoItem, InStr(1, descricaoItem, "C.C") + 4)), 1, 5)
                        
                        DatContaCorrente.Recordset.MoveFirst
                         While Not DatContaCorrente.Recordset.EOF And Achou = False
                        
                            If DatContaCorrente.Recordset.Fields("banc_cd_codigo").Value = Banco And DatContaCorrente.Recordset.Fields("coco_cd_agencia").Value = Agencia And DatContaCorrente.Recordset.Fields("coco_tx_conta").Value = Conta Then
                                TabNotasFiscais.Tab = 1
                                PrepararInsercao
                                CboCCorrente2.Text = DatContaCorrente.Recordset.Fields("DESCCOMBO").Value
                                CboTipoPagto2.Text = "Crédito em Conta"
                                CmdConfirmaduplicata_Click
                                TabNotasFiscais.Tab = 0
                                Achou = True
                            End If
                            
                            DatContaCorrente.Recordset.MoveNext
                            
                        Wend
                        
                        'Apropriação
                        If Not DatContrato.Recordset.EOF Then
                            DatContrato.Recordset.MoveFirst
                        End If
                        
                        
                        Achou = False

                        While Not DatContrato.Recordset.EOF And Achou = False
    
                            If Replace(DatContrato.Recordset.Fields("cofa_tx_contrato").Value, ".", "") = Replace(Replace(Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "INST. CONTRATUAL:") + 18), 1, 17)), ".", ""), Chr(10), "") Then
                                CboContrato.BoundText = DatContrato.Recordset.Fields("cofa_cd_Codigo").Value
                                If Not IsNull(DatContrato.Recordset.Fields("cere_cd_estruturado")) Then
                                    MskPcr.PromptInclude = False
                                    MskPcr.Text = DatContrato.Recordset.Fields("cere_cd_estruturado").Value
                                    MskPcr.PromptInclude = True
                                    MskPcr_LostFocus
                                End If
                                Achou = True
                            End If

                            DatContrato.Recordset.MoveNext

                        Wend

                    Next objSubNode1

                Next objNode
            
                        ElseIf CboOrigem.Text = "ARAXÁ" Then
            
                'Identificador
                CboIdentificador2.BoundText = "74"
        
                Set objNodeList = xmlDoc.selectNodes("//tcLotNFE//tcNFSe")
                                                   
                For Each objNode In objNodeList
                
                    Set objSubNodeList1 = objNode.selectNodes("//tcInfNFSe")
                        
                    For Each objSubNode1 In objSubNodeList1
                
                        'Emissão
                            Set objNoInterno = objSubNode1.selectSingleNode("tsDatEms")
            '                            DtpEmissao.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                            DtpEmissao.Value = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                            
                        'Observação
                            Set objNoInterno = objSubNode1.selectSingleNode("tsObsNfe")
                            TxtObservacao.Text = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                            
                        'Competência
                            Set objNoInterno = objSubNode1.selectSingleNode("tsCpt")
                            DtpEntrada.Value = IIf(Not objNoInterno Is Nothing, "01/" & Format$(CDate(Mid(objNoInterno.Text, 1, 7)), "MM/YY"), Format$(Now, "DD/MM/YY"))
                            
                        'DESCRICAO SERVICO
                            Set objNoInterno = objSubNode1.selectSingleNode("tsDesSvc")
                                descricaoItem = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                            
                        'ValorServico
                            Set objNoInterno = objSubNode1.selectSingleNode("tsVlrSvc")
                                    ValorNFS = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                   
                        'Valor da Nota
                            TxtValor.Text = Format(ValorNFS, "standard")
                                        
                        'VALOR PIS
                            Set objNoInterno = objSubNode1.selectSingleNode("tsVlrPIS")
                                    ValorPis = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                                    
                        'VALOR COFINS
                             Set objNoInterno = objSubNode1.selectSingleNode("tsVlrCOFINS")
                                    ValorCofins = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                                    
                        'VALOR IR
                            Set objNoInterno = objSubNode1.selectSingleNode("tsVlrIR")
                                    ValorIr = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                                    
                        'VALOR CSLL
                            Set objNoInterno = objSubNode1.selectSingleNode("tsVlrCSLL")
                                    ValorCsll = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                                    
                        'VALOR INSS
                            Set objNoInterno = objSubNode1.selectSingleNode("tsVlrINSS")
                                    ValorInss = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                                    
                        'VALOR ISS RETIDO
                            Set objNoInterno = objSubNode1.selectSingleNode("tsVlrISSRet")
                                    ValorIss = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                                    
                        'Descontos Impostos
                            SubQOpenRecordset ResForn, "SELECT DescontosImpostos.desc_cd_desconto, DescontosImpostos.desc_tx_descricao,DescontosImpostos.desc_tx_diarecolhimento,DescontosImpostos.desc_tx_tipobase, DescontosImpostos.desc_tx_fonte, DescontosImpostos.desc_vl_taxa, DescontosImpostos.desc_tx_tipo  FROM DescontosImpostos where descontosimpostos.desc_tx_fonte = 'S'", "Estatico"
                            If Not (ResForn.BOF And ResForn.EOF) Then
                                ResForn.MoveFirst
                               Do While Not ResForn.EOF
                                    
                                    If ResForn!desc_tx_descricao = "PIS" And ValorPis > 0 Then
                                        subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorPis, ResForn!desc_cd_desconto, "", ValorPis / ValorNFS, ""), Vetor1, TDBGrid1
                                    ElseIf ResForn!desc_tx_descricao = "ISS ARAXA" And ValorIss > 0 And IssRetido = "1" Then
                                        subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIss, ResForn!desc_cd_desconto, "", ValorIss / ValorNFS, ""), Vetor1, TDBGrid1
                                    ElseIf ResForn!desc_tx_descricao = "IRRF" And ValorIr > 0 Then
                                        subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIr, ResForn!desc_cd_desconto, "", ValorIr / ValorNFS, ""), Vetor1, TDBGrid1
                                    ElseIf ResForn!desc_tx_descricao = "INSS" And ValorInss > 0 Then
                                        subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorInss, ResForn!desc_cd_desconto, "", ValorInss / ValorNFS, ""), Vetor1, TDBGrid1
                                    ElseIf ResForn!desc_tx_descricao = "CONTRIBUIÇÃO SOCIAL" And ValorCsll > 0 Then
                                         subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCsll, ResForn!desc_cd_desconto, "", ValorCsll / ValorNFS, ""), Vetor1, TDBGrid1
                                    ElseIf ResForn!desc_tx_descricao = "COFINS" And ValorCofins > 0 Then
                                         subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCofins, ResForn!desc_cd_desconto, "", ValorCofins / ValorNFS, ""), Vetor1, TDBGrid1
                                    End If
                                    ResForn.MoveNext
                                    HabilitaBotoes
                               Loop
                               ResForn.Close
                            End If
                            LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
                    
                        Set objSubNodeList2 = objSubNode1.selectNodes("//tcInfItens")
                        For Each objSubNode2 In objSubNodeList2
                        
                            Set objSubNodeList3 = objSubNode2.selectNodes("//tcInfItem")
                        
                            For Each objSubNode3 In objSubNodeList3
                            
                                Set objNoInterno = objSubNode3.selectSingleNode("tsSeqItem")
                                qtdItem = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                        
                                Set objNoInterno = objSubNode3.selectSingleNode("tsDesItem")
                                descricaoItem = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("tsVlrItem")
                                valorItem = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                                
                                'Item da nota
                                subInsereRegistroVetor Array(qtdItem, 1, descricaoItem, valorItem, (1 * CCur(valorItem))), Vetor5, GrdItensNota
                                LblTotalItens = Format(FunSomaItens, "standard")
                                
                            Next objSubNode3
                        
                        Next objSubNode2
                    
                    Next objSubNode1
                
                    Set objSubNodeList1 = objNode.selectNodes("//tcInfTmd")
        
                    For Each objSubNode1 In objSubNodeList1
        
                        Set objNoInterno = objSubNode1.selectSingleNode("tsNumDocTmd")
                         
                         'Fornecedor
                         DatFornecedor.Recordset.MoveFirst
                         Achou = False
        
                         While Not DatFornecedor.Recordset.EOF And Achou = False
        
                             If DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value = objNoInterno.Text Then
                                 CboFornecedor.BoundText = DatFornecedor.Recordset.Fields("focl_cd_forncli").Value
                                 Achou = True
                             End If
        
                             DatFornecedor.Recordset.MoveNext
        
                         Wend
        
                     Next objSubNode1
        
                     Achou = False
        
                     'Duplicata
                     Banco = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "ITAU") + 3), 2, 4))
                     Agencia = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, " AG") + 3), 2, 5))
                     Conta = Mid(Trim(Mid(descricaoItem, InStr(1, descricaoItem, "C.C") + 4)), 1, 5)
        
                     DatContaCorrente.Recordset.MoveFirst
                      While Not DatContaCorrente.Recordset.EOF And Achou = False
        
                         If DatContaCorrente.Recordset.Fields("banc_cd_codigo").Value = Banco And DatContaCorrente.Recordset.Fields("coco_cd_agencia").Value = Agencia And DatContaCorrente.Recordset.Fields("coco_tx_conta").Value = Conta Then
                             TabNotasFiscais.Tab = 1
                             PrepararInsercao
                             CboCCorrente2.Text = DatContaCorrente.Recordset.Fields("DESCCOMBO").Value
                             CboTipoPagto2.Text = "Crédito em Conta"
                             CmdConfirmaduplicata_Click
                             TabNotasFiscais.Tab = 0
                             Achou = True
                         End If
        
                         DatContaCorrente.Recordset.MoveNext
        
                     Wend
                     
                     'Apropriação
                     If Not DatContrato.Recordset.EOF Then
                         DatContrato.Recordset.MoveFirst
                     End If
        
                     Achou = False
        
                     While Not DatContrato.Recordset.EOF And Achou = False
        
                         If Replace(DatContrato.Recordset.Fields("cofa_tx_contrato").Value, ".", "") = Replace(Replace(Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "INST. CONTRATUAL: ") + 17), 1, 18)), ".", ""), Chr(10), "") Then
                             CboContrato.BoundText = DatContrato.Recordset.Fields("cofa_cd_Codigo").Value
                              If Not IsNull(DatContrato.Recordset.Fields("cere_cd_estruturado")) Then
                                 MskPcr.PromptInclude = False
                                 MskPcr.Text = DatContrato.Recordset.Fields("cere_cd_estruturado").Value
                                 MskPcr.PromptInclude = True
                                 MskPcr_LostFocus
                             End If
                             Achou = True
                         End If
        
                         DatContrato.Recordset.MoveNext
        
                    Wend
                    
                Next objNode
                
                ElseIf CboOrigem.Text = "FORTALEZA" Or CboOrigem.Text = "ICAPUI" Or CboOrigem.Text = "VITORIA" Or CboOrigem.Text = "UBERABA" Or CboOrigem.Text = "PARACURU" Or CboOrigem.Text = "MOSSORO" Or CboOrigem.Text = "CUBATAO" Then
                    ImportaXML (DlgAbrirFigura.FileName)
                End If
         End If
        End If
    
    panImportacao.Visible = False
    
    Exit Sub
    
TrataErro:
    If Err Then
        MsgBox Err.Description, vbCritical, "ATENÇÃO"
        
    End If
End Sub

Private Sub ImportaXML(arq As String)

    Dim xmlDoc          As New DOMDocument
    Dim objNodeList     As IXMLDOMNodeList
    Dim objNode         As IXMLDOMNode
    Dim objSubNodeList1 As IXMLDOMNodeList
    Dim objSubNodeList2 As IXMLDOMNodeList
    Dim objSubNodeList3 As IXMLDOMNodeList
    Dim objSubNodeList4 As IXMLDOMNodeList
    Dim objSubNode1     As IXMLDOMNode
    Dim objSubNode2     As IXMLDOMNode
    Dim objSubNode3     As IXMLDOMNode
    Dim objSubNode4     As IXMLDOMNode
    Dim objNoInterno    As IXMLDOMNode
    Dim XVlDesconto     As Double
    Dim ResForn         As ADODB.Recordset
    Dim ValorPis        As Double
    Dim AliquotaIss     As Double
    Dim ValorIss        As Double
    Dim ValorCofins     As Double
    Dim ValorCsll       As Double
    Dim ValorInss       As Double
    Dim ValorIr         As Double
    Dim ValorNFS        As Double
    Dim ValorNOTA       As Double
    Dim IssRetido       As String
    Dim Achou           As Boolean
    Dim qtdItem         As Double
    Dim descricaoItem   As String
    Dim valorItem       As Double
    Dim Agencia         As String
    Dim Conta           As String
    Dim Banco           As String
        

        xmlDoc.async = False
    
        If xmlDoc.Load(DlgAbrirFigura.FileName) = False Then
            MsgBox "Ocorreu um erro ao ler o arquivo.", vbInformation
        Else
            CboStatus.Text = "Compromissado"
            XDuplicata = "I"
            CboHistorico.BoundText = 0
            CboHistorico.Text = ""

            If CboOrigem.Text = "FORTALEZA" Then
            
                'Identificador
                CboIdentificador2.BoundText = "9"

                Set objNodeList = xmlDoc.selectNodes("//NFSE/ns2:Nfse/Nfse")
                    
                For Each objNode In objNodeList
                
                   
                    'Emissão
                    Set objNoInterno = objNode.selectSingleNode("//DataEmissao")
                    DtpEmissao.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    
                    'Observação
                    'Set objNoInterno = objNode.selectSingleNode("//OutrasInformacoes")
                    'TxtObservacao.Text = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                    
                     Set objNoInterno = objNode.selectSingleNode("//Competencia")
                        DtpEntrada.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    

                    Set objSubNodeList1 = objNode.selectNodes("//Servico")
                    
                    For Each objSubNode1 In objSubNodeList1
                        
                        Set objSubNodeList2 = objSubNode1.selectNodes("//Servico/Valores")
                        
                        For Each objSubNode2 In objSubNodeList2
                        
                            Set objNoInterno = objSubNode2.selectSingleNode("IssRetido")
                            IssRetido = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                        
                            Set objSubNodeList3 = objSubNode2.selectNodes("//Valores")
                    
                            For Each objSubNode3 In objSubNodeList3
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorServicos")
                                ValorNFS = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                'Valor da Nota
                                TxtValor.Text = Format(ValorNFS, "standard")
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorPis")
                                ValorPis = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorInss")
                                ValorInss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorCsll")
                                ValorCsll = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorIr")
                                ValorIr = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorIss")
                                ValorIss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorCofins")
                                ValorCofins = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                Set ResForn = New ADODB.Recordset
                                
                                
                                'Descontos Impostos
                                SubQOpenRecordset ResForn, "SELECT DescontosImpostos.desc_cd_desconto, DescontosImpostos.desc_tx_descricao,DescontosImpostos.desc_tx_diarecolhimento,DescontosImpostos.desc_tx_tipobase, DescontosImpostos.desc_tx_fonte, DescontosImpostos.desc_vl_taxa, DescontosImpostos.desc_tx_tipo  FROM DescontosImpostos where descontosimpostos.desc_tx_fonte = 'S'", "Estatico"
                                If Not (ResForn.BOF And ResForn.EOF) Then
                                    ResForn.MoveFirst
                                   Do While Not ResForn.EOF
                                        
                                        If ResForn!desc_tx_descricao = "PIS" And ValorPis > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorPis, ResForn!desc_cd_desconto, "", ValorPis / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "ISS FORTALEZA" And ValorIss > 0 And IssRetido = "1" Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIss, ResForn!desc_cd_desconto, "", ValorIss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "IRRF" And ValorIr > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIr, ResForn!desc_cd_desconto, "", ValorIr / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "INSS" And ValorInss > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorInss, ResForn!desc_cd_desconto, "", ValorInss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "CONTRIBUIÇÃO SOCIAL" And ValorCsll > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCsll, ResForn!desc_cd_desconto, "", ValorCsll / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "COFINS" And ValorCofins > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCofins, ResForn!desc_cd_desconto, "", ValorCofins / ValorNFS, ""), Vetor1, TDBGrid1
                                        End If
                                        ResForn.MoveNext
                                        HabilitaBotoes
                                   Loop
                                   ResForn.Close
                                End If
                                LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
                        
                            Next objSubNode3
                            
                            Set objSubNodeList3 = objSubNode2.selectNodes("//Servico/Valores")
                                                       
                    
                        Next objSubNode2

                        Set objNoInterno = objSubNode1.selectSingleNode("//Servico/Discriminacao")
                        descricaoItem = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                        
            'Item da Nota
                         subInsereRegistroVetor Array(1, 1, descricaoItem, TxtValor.Text, (1 * CCur(TxtValor.Text))), Vetor5, GrdItensNota
                         LblTotalItens = Format(FunSomaItens, "standard")

                        Set objSubNodeList2 = objSubNode1.selectNodes("//TomadorServico//IdentificacaoTomador//CpfCnpj")

                        For Each objSubNode2 In objSubNodeList2

                            Set objNoInterno = objSubNode2.selectSingleNode("Cnpj")
                            
                            'Fornecedor
                            DatFornecedor.Recordset.MoveFirst
                            Achou = False
                                While Not DatFornecedor.Recordset.EOF And Achou = False

                                    If Replace(Replace(Replace(DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value, ".", ""), "/", ""), "-", "") = objNoInterno.Text Then
                                        CboFornecedor.BoundText = DatFornecedor.Recordset.Fields("focl_cd_forncli").Value
                                        Achou = True
                                    End If

                                    DatFornecedor.Recordset.MoveNext

                                Wend

                        Next objSubNode2
                        
                        If Not (Achou = True) Then
                        MsgBox "A operação será interrompida. O fornecedor não foi encontrado.", vbCritical, "ATENÇÃO"
                        cmdNovo_Click
                        Exit Sub
                        
                        End If
                        
                            
                        Achou = False

                        'Duplicata
                        Banco = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "Nº") + 1), 2, 4))
                        Agencia = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "AG.") + 2), 2, 5))
                        Conta = Mid(Trim(Mid(descricaoItem, InStr(1, descricaoItem, "C.C") + 4)), 1, 5)
                        
                        DatContaCorrente.Recordset.MoveFirst
                         While Not DatContaCorrente.Recordset.EOF And Achou = False
                        
                            If DatContaCorrente.Recordset.Fields("banc_cd_codigo").Value = Banco And DatContaCorrente.Recordset.Fields("coco_cd_agencia").Value = Agencia And DatContaCorrente.Recordset.Fields("coco_tx_conta").Value = Conta Then
                                TabNotasFiscais.Tab = 1
                                PrepararInsercao
                                CboCCorrente2.Text = DatContaCorrente.Recordset.Fields("DESCCOMBO").Value
                                CboTipoPagto2.Text = "Crédito em Conta"
                                CmdConfirmaduplicata_Click
                                TabNotasFiscais.Tab = 0
                                Achou = True
                            End If
                            
                            DatContaCorrente.Recordset.MoveNext
                            
                        Wend
                        
                        'Apropriação
                        If Not DatContrato.Recordset.EOF Then
                            DatContrato.Recordset.MoveFirst
                        End If
                        
                        
                        Achou = False

                        While Not DatContrato.Recordset.EOF And Achou = False
    
                            If Replace(DatContrato.Recordset.Fields("cofa_tx_contrato").Value, ".", "") = Replace(Replace(Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "INST. CONTRATUAL:") + 18), 1, 17)), ".", ""), Chr(10), "") Then
                                CboContrato.BoundText = DatContrato.Recordset.Fields("cofa_cd_Codigo").Value
                                If Not IsNull(DatContrato.Recordset.Fields("cere_cd_estruturado")) Then
                                    MskPcr.PromptInclude = False
                                    MskPcr.Text = DatContrato.Recordset.Fields("cere_cd_estruturado").Value
                                    MskPcr.PromptInclude = True
                                    MskPcr_LostFocus
                                End If
                                Achou = True
                            End If

                            DatContrato.Recordset.MoveNext

                        Wend

                    Next objSubNode1

                Next objNode
                
                       ElseIf CboOrigem.Text = "ICAPUI" Then
            
                'Identificador
                CboIdentificador2.BoundText = "9"

                Set objNodeList = xmlDoc.selectNodes("//ConsultarNfseResposta/ListaNfse/CompNfse/Nfse/InfNfse")
                    
                For Each objNode In objNodeList
                                   
                    'Emissão
                    Set objNoInterno = objNode.selectSingleNode("//DataEmissao")
                    DtpEmissao.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    
                    'Observação
                    'Set objNoInterno = objNode.selectSingleNode("//OutrasInformacoes")
                    'TxtObservacao.Text = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                    
                     Set objNoInterno = objNode.selectSingleNode("//Competencia")
                        DtpEntrada.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    

                    Set objSubNodeList1 = objNode.selectNodes("//Servico")
                    
                    For Each objSubNode1 In objSubNodeList1
                        
                        Set objSubNodeList2 = objSubNode1.selectNodes("//Servico/Valores")
                        
                        For Each objSubNode2 In objSubNodeList2
                        
                            Set objNoInterno = objSubNode2.selectSingleNode("IssRetido")
                            IssRetido = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                        
                            Set objSubNodeList3 = objSubNode2.selectNodes("//Valores")
                    
                            For Each objSubNode3 In objSubNodeList3
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorServicos")
                                ValorNFS = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                'Valor da Nota
                                TxtValor.Text = Format(ValorNFS, "standard")
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorPis")
                                ValorPis = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorInss")
                                ValorInss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorCsll")
                                ValorCsll = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorIr")
                                ValorIr = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorIss")
                                ValorIss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorCofins")
                                ValorCofins = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                Set ResForn = New ADODB.Recordset
                                
                                
                                'Descontos Impostos
                                SubQOpenRecordset ResForn, "SELECT DescontosImpostos.desc_cd_desconto, DescontosImpostos.desc_tx_descricao,DescontosImpostos.desc_tx_diarecolhimento,DescontosImpostos.desc_tx_tipobase, DescontosImpostos.desc_tx_fonte, DescontosImpostos.desc_vl_taxa, DescontosImpostos.desc_tx_tipo  FROM DescontosImpostos where descontosimpostos.desc_tx_fonte = 'S'", "Estatico"
                                If Not (ResForn.BOF And ResForn.EOF) Then
                                    ResForn.MoveFirst
                                   Do While Not ResForn.EOF
                                        
                                        If ResForn!desc_tx_descricao = "PIS" And ValorPis > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorPis, ResForn!desc_cd_desconto, "", ValorPis / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "ISS ICAPUI" And ValorIss > 0 And IssRetido = "1" Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIss, ResForn!desc_cd_desconto, "", ValorIss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "IRRF" And ValorIr > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIr, ResForn!desc_cd_desconto, "", ValorIr / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "INSS" And ValorInss > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorInss, ResForn!desc_cd_desconto, "", ValorInss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "CONTRIBUIÇÃO SOCIAL" And ValorCsll > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCsll, ResForn!desc_cd_desconto, "", ValorCsll / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "COFINS" And ValorCofins > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCofins, ResForn!desc_cd_desconto, "", ValorCofins / ValorNFS, ""), Vetor1, TDBGrid1
                                        End If
                                        ResForn.MoveNext
                                        HabilitaBotoes
                                   Loop
                                   ResForn.Close
                                End If
                                LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
                        
                            Next objSubNode3
                            
                            Set objSubNodeList3 = objSubNode2.selectNodes("//Servico/Valores")
                            
                        Next objSubNode2

                        Set objNoInterno = objSubNode1.selectSingleNode("//Servico/Discriminacao")
                        descricaoItem = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                        
                        'Item da Nota
                        subInsereRegistroVetor Array(1, 1, descricaoItem, TxtValor.Text, (1 * CCur(TxtValor.Text))), Vetor5, GrdItensNota
                        LblTotalItens = Format(FunSomaItens, "standard")
                        
                        Set objSubNodeList2 = objSubNode1.selectNodes("//TomadorServico//IdentificacaoTomador//CpfCnpj")

                        For Each objSubNode2 In objSubNodeList2

                            Set objNoInterno = objSubNode2.selectSingleNode("Cnpj")
                            
                            'Fornecedor
                            DatFornecedor.Recordset.MoveFirst
                            Achou = False
                                While Not DatFornecedor.Recordset.EOF And Achou = False

                                    If Replace(Replace(Replace(DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value, ".", ""), "/", ""), "-", "") = objNoInterno.Text Then
                                        CboFornecedor.BoundText = DatFornecedor.Recordset.Fields("focl_cd_forncli").Value
                                        Achou = True
                                    End If

                                    DatFornecedor.Recordset.MoveNext

                                Wend

                        Next objSubNode2
                        
                        If Not (Achou = True) Then
                        MsgBox "A operação será interrompida. O fornecedor não foi encontrado.", vbCritical, "ATENÇÃO"
                        cmdNovo_Click
                        Exit Sub
                        
                        End If
                        
                            
                        Achou = False

                        'Duplicata
                        Banco = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "Nº") + 1), 2, 4))
                        Agencia = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "AG.") + 2), 2, 5))
                        Conta = Mid(Trim(Mid(descricaoItem, InStr(1, descricaoItem, "C.C") + 4)), 1, 5)
                        
                        DatContaCorrente.Recordset.MoveFirst
                         While Not DatContaCorrente.Recordset.EOF And Achou = False
                        
                            If DatContaCorrente.Recordset.Fields("banc_cd_codigo").Value = Banco And DatContaCorrente.Recordset.Fields("coco_cd_agencia").Value = Agencia And DatContaCorrente.Recordset.Fields("coco_tx_conta").Value = Conta Then
                                TabNotasFiscais.Tab = 1
                                PrepararInsercao
                                CboCCorrente2.Text = DatContaCorrente.Recordset.Fields("DESCCOMBO").Value
                                CboTipoPagto2.Text = "Crédito em Conta"
                                CmdConfirmaduplicata_Click
                                TabNotasFiscais.Tab = 0
                                Achou = True
                            End If
                            
                            DatContaCorrente.Recordset.MoveNext
                            
                        Wend
                        
                        'Apropriação
                        If Not DatContrato.Recordset.EOF Then
                            DatContrato.Recordset.MoveFirst
                        End If
                        
                        
                        Achou = False

                        While Not DatContrato.Recordset.EOF And Achou = False
    
                            If Replace(DatContrato.Recordset.Fields("cofa_tx_contrato").Value, ".", "") = Replace(Replace(Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "INST. CONTRATUAL:") + 18), 1, 17)), ".", ""), Chr(10), "") Then
                                CboContrato.BoundText = DatContrato.Recordset.Fields("cofa_cd_Codigo").Value
                                If Not IsNull(DatContrato.Recordset.Fields("cere_cd_estruturado")) Then
                                    MskPcr.PromptInclude = False
                                    MskPcr.Text = DatContrato.Recordset.Fields("cere_cd_estruturado").Value
                                    MskPcr.PromptInclude = True
                                    MskPcr_LostFocus
                                End If
                                Achou = True
                            End If

                            DatContrato.Recordset.MoveNext

                        Wend

                    Next objSubNode1

                Next objNode
            
                        ElseIf CboOrigem.Text = "VITORIA" Then
            
                'Identificador
                CboIdentificador2.BoundText = "9"

                Set objNodeList = xmlDoc.selectNodes("//ConsultarNfseFaixaResposta/ListaNfse/CompNfse/Nfse/InfNfse")
                   
                For Each objNode In objNodeList
                
                   
                    'Emissão
                    Set objNoInterno = objNode.selectSingleNode("//DataEmissao")
                    DtpEmissao.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    
                    'Observação
                    'Set objNoInterno = objNode.selectSingleNode("//OutrasInformacoes")
                    'TxtObservacao.Text = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                    
                     Set objNoInterno = objNode.selectSingleNode("//Competencia")
                        DtpEntrada.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    

                    Set objSubNodeList1 = objNode.selectNodes("//DeclaracaoPrestacaoServico/InfDeclaracaoPrestacaoServico")
                    
                    For Each objSubNode1 In objSubNodeList1
                    
                       
                        
                        Set objSubNodeList2 = objSubNode1.selectNodes("//Servico")
                        
                        For Each objSubNode2 In objSubNodeList2
                        
                            Set objNoInterno = objSubNode2.selectSingleNode("IssRetido")
                            IssRetido = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                        
                            Set objSubNodeList3 = objSubNode2.selectNodes("//Valores")
                    
                            For Each objSubNode3 In objSubNodeList3
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorServicos")
                                ValorNFS = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                'Valor da Nota
                                TxtValor.Text = Format(ValorNFS, "standard")
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorPis")
                                ValorPis = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorInss")
                                ValorInss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorCsll")
                                ValorCsll = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorIr")
                                ValorIr = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorIss")
                                ValorIss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorCofins")
                                ValorCofins = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                Set ResForn = New ADODB.Recordset
                                
                                
                                'Descontos Impostos
                                SubQOpenRecordset ResForn, "SELECT DescontosImpostos.desc_cd_desconto, DescontosImpostos.desc_tx_descricao,DescontosImpostos.desc_tx_diarecolhimento,DescontosImpostos.desc_tx_tipobase, DescontosImpostos.desc_tx_fonte, DescontosImpostos.desc_vl_taxa, DescontosImpostos.desc_tx_tipo  FROM DescontosImpostos where descontosimpostos.desc_tx_fonte = 'S'", "Estatico"
                                If Not (ResForn.BOF And ResForn.EOF) Then
                                    ResForn.MoveFirst
                                   Do While Not ResForn.EOF
                                        
                                        If ResForn!desc_tx_descricao = "PIS" And ValorPis > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorPis, ResForn!desc_cd_desconto, "", ValorPis / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "ISS VITORIA" And ValorIss > 0 And IssRetido = "1" Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIss, ResForn!desc_cd_desconto, "", ValorIss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "IRRF" And ValorIr > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIr, ResForn!desc_cd_desconto, "", ValorIr / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "INSS" And ValorInss > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorInss, ResForn!desc_cd_desconto, "", ValorInss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "CONTRIBUIÇÃO SOCIAL" And ValorCsll > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCsll, ResForn!desc_cd_desconto, "", ValorCsll / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "COFINS" And ValorCofins > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCofins, ResForn!desc_cd_desconto, "", ValorCofins / ValorNFS, ""), Vetor1, TDBGrid1
                                        End If
                                        ResForn.MoveNext
                                        HabilitaBotoes
                                   Loop
                                   ResForn.Close
                                End If
                                LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
                        
                            Next objSubNode3
                            
                            Set objSubNodeList3 = objSubNode2.selectNodes("//Servico/Valores")
                    
                        Next objSubNode2

                        Set objNoInterno = objSubNode1.selectSingleNode("//Servico/Discriminacao")
                        descricaoItem = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                        
                        'Item da Nota
                        subInsereRegistroVetor Array(1, 1, descricaoItem, TxtValor.Text, (1 * CCur(TxtValor.Text))), Vetor5, GrdItensNota
                        LblTotalItens = Format(FunSomaItens, "standard")
                            
                        Set objSubNodeList2 = objSubNode1.selectNodes("//Tomador//IdentificacaoTomador//CpfCnpj")

                        For Each objSubNode2 In objSubNodeList2

                            Set objNoInterno = objSubNode2.selectSingleNode("Cnpj")
                            
                            'Fornecedor
                            DatFornecedor.Recordset.MoveFirst
                            Achou = False
                                While Not DatFornecedor.Recordset.EOF And Achou = False

                                    If Replace(Replace(Replace(DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value, ".", ""), "/", ""), "-", "") = objNoInterno.Text Then
                                        CboFornecedor.BoundText = DatFornecedor.Recordset.Fields("focl_cd_forncli").Value
                                        Achou = True
                                    End If

                                    DatFornecedor.Recordset.MoveNext

                                Wend

                        Next objSubNode2
                        
                        If Not (Achou = True) Then
                        MsgBox "A operação será interrompida. O fornecedor não foi encontrado.", vbCritical, "ATENÇÃO"
                        cmdNovo_Click
                        Exit Sub
                        
                        End If
                        
                            
                        Achou = False

                        'Duplicata
                        Banco = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "Nº") + 1), 2, 4))
                        Agencia = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "AG.") + 2), 2, 5))
                        Conta = Mid(Trim(Mid(descricaoItem, InStr(1, descricaoItem, "C.C") + 4)), 1, 5)
                        
                        DatContaCorrente.Recordset.MoveFirst
                         While Not DatContaCorrente.Recordset.EOF And Achou = False
                        
                            If DatContaCorrente.Recordset.Fields("banc_cd_codigo").Value = Banco And DatContaCorrente.Recordset.Fields("coco_cd_agencia").Value = Agencia And DatContaCorrente.Recordset.Fields("coco_tx_conta").Value = Conta Then
                                TabNotasFiscais.Tab = 1
                                PrepararInsercao
                                CboCCorrente2.Text = DatContaCorrente.Recordset.Fields("DESCCOMBO").Value
                                CboTipoPagto2.Text = "Crédito em Conta"
                                CmdConfirmaduplicata_Click
                                TabNotasFiscais.Tab = 0
                                Achou = True
                            End If
                            
                            DatContaCorrente.Recordset.MoveNext
                            
                        Wend
                        
                        'Apropriação
                        If Not DatContrato.Recordset.EOF Then
                            DatContrato.Recordset.MoveFirst
                        End If
                        
                        
                        Achou = False

                        While Not DatContrato.Recordset.EOF And Achou = False
    
                            If Replace(DatContrato.Recordset.Fields("cofa_tx_contrato").Value, ".", "") = Replace(Replace(Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "INST. CONTRATUAL:") + 18), 1, 17)), ".", ""), Chr(10), "") Then
                                CboContrato.BoundText = DatContrato.Recordset.Fields("cofa_cd_Codigo").Value
                                If Not IsNull(DatContrato.Recordset.Fields("cere_cd_estruturado")) Then
                                    MskPcr.PromptInclude = False
                                    MskPcr.Text = DatContrato.Recordset.Fields("cere_cd_estruturado").Value
                                    MskPcr.PromptInclude = True
                                    MskPcr_LostFocus
                                End If
                                Achou = True
                            End If

                            DatContrato.Recordset.MoveNext

                        Wend

                    Next objSubNode1

                Next objNode
                
                        ElseIf CboOrigem.Text = "PARACURU" Then
            
                'Identificador
                CboIdentificador2.BoundText = "9"

                Set objNodeList = xmlDoc.selectNodes("//ConsultarNfseResposta/ListaNfse/CompNfse/Nfse/InfNfse")
                    
                For Each objNode In objNodeList
                    'Emissão
                    Set objNoInterno = objNode.selectSingleNode("//DataEmissao")
                    DtpEmissao.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    
                    'Observação
                    'Set objNoInterno = objNode.selectSingleNode("//OutrasInformacoes")
                    'TxtObservacao.Text = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                    
                     Set objNoInterno = objNode.selectSingleNode("//Competencia")
                        DtpEntrada.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    

                    Set objSubNodeList1 = objNode.selectNodes("//Servico")
                    
                    For Each objSubNode1 In objSubNodeList1
                                            
                        Set objSubNodeList2 = objSubNode1.selectNodes("//Servico/Valores")
                        
                        For Each objSubNode2 In objSubNodeList2
                        
                            Set objNoInterno = objSubNode2.selectSingleNode("IssRetido")
                            IssRetido = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                        
                            Set objSubNodeList3 = objSubNode2.selectNodes("//Valores")
                    
                            For Each objSubNode3 In objSubNodeList3
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorServicos")
                                ValorNFS = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                'Valor da Nota
                                TxtValor.Text = Format(ValorNFS, "standard")
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorPis")
                                ValorPis = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                'Set objNoInterno = objSubNode3.selectSingleNode("ValorInss")
                                'ValorInss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorCsll")
                                ValorCsll = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorIr")
                                ValorIr = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorIss")
                                ValorIss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorCofins")
                                ValorCofins = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                Set ResForn = New ADODB.Recordset
                                
                                
                                'Descontos Impostos
                                SubQOpenRecordset ResForn, "SELECT DescontosImpostos.desc_cd_desconto, DescontosImpostos.desc_tx_descricao,DescontosImpostos.desc_tx_diarecolhimento,DescontosImpostos.desc_tx_tipobase, DescontosImpostos.desc_tx_fonte, DescontosImpostos.desc_vl_taxa, DescontosImpostos.desc_tx_tipo  FROM DescontosImpostos where descontosimpostos.desc_tx_fonte = 'S'", "Estatico"
                                If Not (ResForn.BOF And ResForn.EOF) Then
                                    ResForn.MoveFirst
                                   Do While Not ResForn.EOF
                                        
                                        If ResForn!desc_tx_descricao = "PIS" And ValorPis > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorPis, ResForn!desc_cd_desconto, "", ValorPis / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "ISS PARACURU" And ValorIss > 0 And IssRetido = "1" Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIss, ResForn!desc_cd_desconto, "", ValorIss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "IRRF" And ValorIr > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIr, ResForn!desc_cd_desconto, "", ValorIr / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "INSS" And ValorInss > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorInss, ResForn!desc_cd_desconto, "", ValorInss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "CONTRIBUIÇÃO SOCIAL" And ValorCsll > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCsll, ResForn!desc_cd_desconto, "", ValorCsll / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "COFINS" And ValorCofins > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCofins, ResForn!desc_cd_desconto, "", ValorCofins / ValorNFS, ""), Vetor1, TDBGrid1
                                        End If
                                        ResForn.MoveNext
                                        HabilitaBotoes
                                   Loop
                                   ResForn.Close
                                End If
                                LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
                        
                            Next objSubNode3
                            
                            Set objSubNodeList3 = objSubNode2.selectNodes("//Servico/Valores")
                            
                        Next objSubNode2

                        Set objNoInterno = objSubNode1.selectSingleNode("//Servico/Discriminacao")
                        descricaoItem = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                        
                        'Item da Nota
                        subInsereRegistroVetor Array(1, 1, descricaoItem, TxtValor.Text, (1 * CCur(TxtValor.Text))), Vetor5, GrdItensNota
                        LblTotalItens = Format(FunSomaItens, "standard")
                            
                        Set objSubNodeList2 = objSubNode1.selectNodes("//TomadorServico//IdentificacaoTomador//CpfCnpj")

                        For Each objSubNode2 In objSubNodeList2

                            Set objNoInterno = objSubNode2.selectSingleNode("Cnpj")
                            
                            'Fornecedor
                            DatFornecedor.Recordset.MoveFirst
                            Achou = False
                                While Not DatFornecedor.Recordset.EOF And Achou = False

                                    If Replace(Replace(Replace(DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value, ".", ""), "/", ""), "-", "") = objNoInterno.Text Then
                                        CboFornecedor.BoundText = DatFornecedor.Recordset.Fields("focl_cd_forncli").Value
                                        Achou = True
                                    End If

                                    DatFornecedor.Recordset.MoveNext

                                Wend

                        Next objSubNode2
                        
                        If Not (Achou = True) Then
                        MsgBox "A operação será interrompida. O fornecedor não foi encontrado.", vbCritical, "ATENÇÃO"
                        cmdNovo_Click
                        Exit Sub
                        
                        End If
                        
                            
                        Achou = False

                        'Duplicata
                        Banco = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "Nº") + 1), 2, 4))
                        Agencia = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "AG.") + 2), 2, 5))
                        Conta = Mid(Trim(Mid(descricaoItem, InStr(1, descricaoItem, "C.C") + 4)), 1, 5)
                        
                        DatContaCorrente.Recordset.MoveFirst
                         While Not DatContaCorrente.Recordset.EOF And Achou = False
                        
                            If DatContaCorrente.Recordset.Fields("banc_cd_codigo").Value = Banco And DatContaCorrente.Recordset.Fields("coco_cd_agencia").Value = Agencia And DatContaCorrente.Recordset.Fields("coco_tx_conta").Value = Conta Then
                                TabNotasFiscais.Tab = 1
                                PrepararInsercao
                                CboCCorrente2.Text = DatContaCorrente.Recordset.Fields("DESCCOMBO").Value
                                CboTipoPagto2.Text = "Crédito em Conta"
                                CmdConfirmaduplicata_Click
                                TabNotasFiscais.Tab = 0
                                Achou = True
                            End If
                            
                            DatContaCorrente.Recordset.MoveNext
                            
                        Wend
                        
                        'Apropriação
                        If Not DatContrato.Recordset.EOF Then
                            DatContrato.Recordset.MoveFirst
                        End If
                        
                        
                        Achou = False

                        While Not DatContrato.Recordset.EOF And Achou = False
    
                            If Replace(DatContrato.Recordset.Fields("cofa_tx_contrato").Value, ".", "") = Replace(Replace(Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "INST. CONTRATUAL:") + 18), 1, 17)), ".", ""), Chr(10), "") Then
                                CboContrato.BoundText = DatContrato.Recordset.Fields("cofa_cd_Codigo").Value
                                If Not IsNull(DatContrato.Recordset.Fields("cere_cd_estruturado")) Then
                                    MskPcr.PromptInclude = False
                                    MskPcr.Text = DatContrato.Recordset.Fields("cere_cd_estruturado").Value
                                    MskPcr.PromptInclude = True
                                    MskPcr_LostFocus
                                End If
                                Achou = True
                            End If

                            DatContrato.Recordset.MoveNext

                        Wend

                    Next objSubNode1

                Next objNode
                
            ElseIf CboOrigem.Text = "UBERABA" Then
            
                ' - Alterações em 16/12/2022 por Paulo garcia (NFSe versão 2.02)
                
                'Identificador
                CboIdentificador2.BoundText = "9"

                Set objNodeList = xmlDoc.selectNodes("//CompNfse/Nfse/InfNfse")
                    
                ' //CompNfse/Nfse/InfNfse
                For Each objNode In objNodeList
                   
                    ' - Data de Emissão
                    Set objNoInterno = objNode.selectSingleNode("//DataEmissao")
                    DtpEmissao.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    
                    ' - Observação
                    Set objNoInterno = objNode.selectSingleNode("//OutrasInformacoes")
                    If objNoInterno Is Nothing Then
                        TxtObservacao.Text = ""
                    Else
                        TxtObservacao.Text = objNoInterno.Text
                    End If
                    
                    ' - Aliquota ISS
                    Set objNoInterno = objNode.selectSingleNode("//ValoresNfse/Aliquota")
                    If objNoInterno Is Nothing Then
                        AliquotaIss = 0
                    Else
                        AliquotaIss = CDbl(Replace(objNoInterno.Text, ".", ","))
                    End If

                    ' - Valor ISS retido
                    Set objNoInterno = objNode.selectSingleNode("//ValoresNfse/ValorIss")
                    If objNoInterno Is Nothing Then
                        ValorIss = 0
                    Else
                        ValorIss = CDbl(Replace(objNoInterno.Text, ".", ","))
                    End If
                    
                    ' - Lista de Serviços
                    Set objSubNodeList1 = objNode.selectNodes("//DeclaracaoPrestacaoServico/InfDeclaracaoPrestacaoServico")
                    
                    ' //CompNfse/Nfse/InfNfse/DeclaracaoPrestacaoServico/InfDeclaracaoPrestacaoServico
                    For Each objSubNode1 In objSubNodeList1
                        
                        ' - Data de Entrada/Competência
                        Set objNoInterno = objSubNode1.selectSingleNode("//Competencia")
                        DtpEntrada.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    
                        Set objSubNodeList2 = objSubNode1.selectNodes("//Servico")
                        
                        ' //CompNfse/Nfse/InfNfse/DeclaracaoPrestacaoServico/InfDeclaracaoPrestacaoServico/Servico
                        For Each objSubNode2 In objSubNodeList2
                        
                            ' - ISS Retido
                            Set objNoInterno = objSubNode2.selectSingleNode("//IssRetido")
                            IssRetido = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                            
                            ' - Descrição
                            Set objNoInterno = objSubNode2.selectSingleNode("//Discriminacao")
                            descricaoItem = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                            
                            Set objSubNodeList3 = objSubNode2.selectNodes("//Valores")

                            ' //CompNfse/Nfse/InfNfse/DeclaracaoPrestacaoServico/InfDeclaracaoPrestacaoServico/Servico/Valores
                            For Each objSubNode3 In objSubNodeList3

                                ' - Valor do Serviço
                                Set objNoInterno = objSubNode3.selectSingleNode("//ValorServicos")
                                ValorNFS = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                ' - Valor da Nota (ValorNFS formatado)
                                TxtValor.Text = Format(ValorNFS, "standard")
                                
                                ' - Valor PIS
                                Set objNoInterno = objSubNode3.selectSingleNode("//ValorPis")
                                'ValorPis = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                If objNoInterno Is Nothing Then
                                    ValorPis = 0
                                Else
                                    ValorPis = CDbl(Replace(objNoInterno.Text, ".", ","))
                                End If
                                
                                '***** Alterado por Dino em 10-12-2021 para ajustar erro na importação. Troca do IIF para o IF clássico. Mônica do financeiro informou que não tem Valor de INSS para as notas de uberada ******
                                Set objNoInterno = objSubNode3.selectSingleNode("//ValorInss")
                                'ValorInss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                If objNoInterno Is Nothing Then
                                    ValorInss = 0
                                Else
                                    ValorInss = CDbl(Replace(objNoInterno.Text, ".", ","))
                                End If
                                
                                ' - Valor CSLL
                                Set objNoInterno = objSubNode3.selectSingleNode("//ValorCsll")
                                'ValorCsll = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                If objNoInterno Is Nothing Then
                                    ValorCsll = 0
                                Else
                                    ValorCsll = CDbl(Replace(objNoInterno.Text, ".", ","))
                                End If
                                
                                ' - Valor IR
                                Set objNoInterno = objSubNode3.selectSingleNode("//ValorIr")
                                'ValorIr = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                If objNoInterno Is Nothing Then
                                    ValorIr = 0
                                Else
                                    ValorIr = CDbl(Replace(objNoInterno.Text, ".", ","))
                                End If
                                
                                ' - Valor ISS (movido para //CompNfse/Nfse/InfNfse/ValoresNfse/ValorIss)
                                'Set objNoInterno = objSubNode3.selectSingleNode("ValorIss")
                                'ValorIss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                'If objNoInterno Is Nothing Then
                                '    ValorIss = 0
                                'Else
                                '    ValorIss = CDbl(Replace(objNoInterno.Text, ".", ","))
                                'End If
                                
                                ' - Valor Cofins
                                Set objNoInterno = objSubNode3.selectSingleNode("//ValorCofins")
                                'ValorCofins = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                If objNoInterno Is Nothing Then
                                    ValorCofins = 0
                                Else
                                    ValorCofins = CDbl(Replace(objNoInterno.Text, ".", ","))
                                End If
                                
                                Set ResForn = New ADODB.Recordset
                                
                                'Descontos Impostos
                                SubQOpenRecordset ResForn, "SELECT DescontosImpostos.desc_cd_desconto, DescontosImpostos.desc_tx_descricao,DescontosImpostos.desc_tx_diarecolhimento,DescontosImpostos.desc_tx_tipobase, DescontosImpostos.desc_tx_fonte, DescontosImpostos.desc_vl_taxa, DescontosImpostos.desc_tx_tipo  FROM DescontosImpostos where descontosimpostos.desc_tx_fonte = 'S'", "Estatico"
                                If Not (ResForn.BOF And ResForn.EOF) Then
                                
                                    ResForn.MoveFirst
                                    
                                    Do While Not ResForn.EOF
                                        
                                        If ResForn!desc_tx_descricao = "PIS" And ValorPis > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorPis, ResForn!desc_cd_desconto, "", ValorPis / ValorNFS, ""), Vetor1, TDBGrid1
                                        ' ElseIf ResForn!desc_tx_descricao = "ISS UBERABA" And ValorIss > 0 And IssRetido = "1" Then
                                        ElseIf ResForn!desc_tx_descricao = "ISS UBERABA" And ResForn!desc_vl_taxa = AliquotaIss And ValorIss > 0 And IssRetido = "1" Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIss, ResForn!desc_cd_desconto, "", ValorIss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "IRRF" And ValorIr > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIr, ResForn!desc_cd_desconto, "", ValorIr / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "INSS" And ValorInss > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorInss, ResForn!desc_cd_desconto, "", ValorInss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "CONTRIBUIÇÃO SOCIAL" And ValorCsll > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCsll, ResForn!desc_cd_desconto, "", ValorCsll / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "COFINS" And ValorCofins > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCofins, ResForn!desc_cd_desconto, "", ValorCofins / ValorNFS, ""), Vetor1, TDBGrid1
                                        End If
                                        ResForn.MoveNext
                                        HabilitaBotoes
                                        
                                   Loop
                                   
                                   ResForn.Close
                                   
                                End If
                                LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
                        
                            Next objSubNode3
                                                
                        Next objSubNode2
                        
                        ' - Item da Nota
                         subInsereRegistroVetor Array(1, 1, descricaoItem, TxtValor.Text, (1 * CCur(TxtValor.Text))), Vetor5, GrdItensNota
                         LblTotalItens = Format(FunSomaItens, "standard")

                        ' //CompNfse/Nfse/InfNfse/DeclaracaoPrestacaoServico/InfDeclaracaoPrestacaoServico/Tomador/IdentificacaoTomador/CpfCnpj
                        Set objSubNodeList2 = objSubNode1.selectNodes("//Tomador/IdentificacaoTomador/CpfCnpj")

                        For Each objSubNode2 In objSubNodeList2

                            Set objNoInterno = objSubNode2.selectSingleNode("Cnpj")
                            
                            'Fornecedor
                            DatFornecedor.Recordset.MoveFirst
                            Achou = False
                                While Not DatFornecedor.Recordset.EOF And Achou = False

                                    If Replace(Replace(Replace(DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value, ".", ""), "/", ""), "-", "") = objNoInterno.Text Then
                                        CboFornecedor.BoundText = DatFornecedor.Recordset.Fields("focl_cd_forncli").Value
                                        Achou = True
                                    End If

                                    DatFornecedor.Recordset.MoveNext

                                Wend

                        Next objSubNode2
                        
                        If Not (Achou = True) Then
                        MsgBox "A operação será interrompida. O fornecedor não foi encontrado.", vbCritical, "ATENÇÃO"
                        cmdNovo_Click
                        Exit Sub
                        
                        End If
                        
                            
                        Achou = False

                        'Duplicata
                        Banco = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "Nº") + 1), 2, 4))
                        Agencia = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "AG.") + 2), 2, 5))
                        Conta = Mid(Trim(Mid(descricaoItem, InStr(1, descricaoItem, "C.C") + 4)), 1, 5)
                        
                        DatContaCorrente.Recordset.MoveFirst
                         While Not DatContaCorrente.Recordset.EOF And Achou = False
                        
                            If DatContaCorrente.Recordset.Fields("banc_cd_codigo").Value = Banco And DatContaCorrente.Recordset.Fields("coco_cd_agencia").Value = Agencia And DatContaCorrente.Recordset.Fields("coco_tx_conta").Value = Conta Then
                                TabNotasFiscais.Tab = 1
                                PrepararInsercao
                                CboCCorrente2.Text = DatContaCorrente.Recordset.Fields("DESCCOMBO").Value
                                CboTipoPagto2.Text = "Crédito em Conta"
                                CmdConfirmaduplicata_Click
                                TabNotasFiscais.Tab = 0
                                Achou = True
                            End If
                            
                            DatContaCorrente.Recordset.MoveNext
                            
                        Wend
                        
                        'Apropriação
                        If Not DatContrato.Recordset.EOF Then
                            DatContrato.Recordset.MoveFirst
                        End If
                        
                        
                        Achou = False

                        While Not DatContrato.Recordset.EOF And Achou = False
    
                            If Replace(DatContrato.Recordset.Fields("cofa_tx_contrato").Value, ".", "") = Replace(Replace(Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "INST. CONTRATUAL:") + 18), 1, 17)), ".", ""), Chr(10), "") Then
                                CboContrato.BoundText = DatContrato.Recordset.Fields("cofa_cd_Codigo").Value
                                If Not IsNull(DatContrato.Recordset.Fields("cere_cd_estruturado")) Then
                                    MskPcr.PromptInclude = False
                                    MskPcr.Text = DatContrato.Recordset.Fields("cere_cd_estruturado").Value
                                    MskPcr.PromptInclude = True
                                    MskPcr_LostFocus
                                End If
                                Achou = True
                            End If

                            DatContrato.Recordset.MoveNext

                        Wend

                    Next objSubNode1

                Next objNode
                
            ElseIf CboOrigem.Text = "CUBATAO" Then
            
'
'           Bloco comentaddo por Paulo Garcia em 12/05/2022
'           Mudança de layout do arquivo XML da prefeitura de Cubatão
'           -----------------------------------------------------------------------
'
'                'Identificador
'                CboIdentificador2.BoundText = "9"
'
'                Set objNodeList = xmlDoc.selectNodes("//ConsultarNfseFaixaResposta/ListaNfse/CompNfse/Nfse/InfNfse")
'
'                For Each objNode In objNodeList
'
'                    'Emissão
'                    Set objNoInterno = objNode.selectSingleNode("//DataEmissao")
'                    DtpEmissao.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
'
'                    'Observação
'                    'Set objNoInterno = objNode.selectSingleNode("//OutrasInformacoes")
'                    'TxtObservacao.Text = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
'
'                     'Set objNoInterno = objNode.selectSingleNode("//Competencia")
'                        'DtpEntrada.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
'
'
'                    'Set objSubNodeList1 = objNode.selectNodes("//Servico")
'                    Set objSubNodeList1 = objNode.selectNodes("//DeclaracaoPrestacaoServico/InfDeclaracaoPrestacaoServico/Servico")
'
'                    For Each objSubNode1 In objSubNodeList1
'                        Set objNoInterno = objSubNode1.selectSingleNode("IssRetido")
'                        IssRetido = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
'
'                        Set objSubNodeList2 = objSubNode1.selectNodes("//Servico/Valores")
'
'                        For Each objSubNode2 In objSubNodeList2
'                            'Set objNoInterno = objSubNode2.selectSingleNode("IssRetido")
'                            'IssRetido = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
'
'                            Set objSubNodeList3 = objSubNode2.selectNodes("//Valores")
'
'                            For Each objSubNode3 In objSubNodeList3
'
'                                Set objNoInterno = objSubNode3.selectSingleNode("ValorServicos")
'                                ValorNFS = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
'
'                                'Valor da Nota
'                                TxtValor.Text = Format(ValorNFS, "standard")
'
'                                Set objNoInterno = objSubNode3.selectSingleNode("ValorPis")
'                                ValorPis = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
'
'                                Set objNoInterno = objSubNode3.selectSingleNode("ValorInss")
'                                ValorInss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
'
'                                Set objNoInterno = objSubNode3.selectSingleNode("ValorCsll")
'                                ValorCsll = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
'
'                                Set objNoInterno = objSubNode3.selectSingleNode("ValorIr")
'                                ValorIr = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
'
'                                Set objNoInterno = objSubNode3.selectSingleNode("ValorIss")
'                                ValorIss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
'
'                                Set objNoInterno = objSubNode3.selectSingleNode("ValorCofins")
'                                ValorCofins = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
'                                Set ResForn = New ADODB.Recordset
'
'                                'Descontos Impostos
'                                SubQOpenRecordset ResForn, "SELECT DescontosImpostos.desc_cd_desconto, DescontosImpostos.desc_tx_descricao,DescontosImpostos.desc_tx_diarecolhimento,DescontosImpostos.desc_tx_tipobase, DescontosImpostos.desc_tx_fonte, DescontosImpostos.desc_vl_taxa, DescontosImpostos.desc_tx_tipo  FROM DescontosImpostos where descontosimpostos.desc_tx_fonte = 'S'", "Estatico"
'                                If Not (ResForn.BOF And ResForn.EOF) Then
'                                    ResForn.MoveFirst
'                                   Do While Not ResForn.EOF
'
'                                        If ResForn!desc_tx_descricao = "PIS" And ValorPis > 0 Then
'                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorPis, ResForn!desc_cd_desconto, "", ValorPis / ValorNFS, ""), Vetor1, TDBGrid1
'                                        ElseIf ResForn!desc_tx_descricao = "ISS CUBATAO" And ValorIss > 0 And IssRetido = "1" Then
'                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIss, ResForn!desc_cd_desconto, "", ValorIss / ValorNFS, ""), Vetor1, TDBGrid1
'                                        ElseIf ResForn!desc_tx_descricao = "IRRF" And ValorIr > 0 Then
'                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIr, ResForn!desc_cd_desconto, "", ValorIr / ValorNFS, ""), Vetor1, TDBGrid1
'                                        ElseIf ResForn!desc_tx_descricao = "INSS" And ValorInss > 0 Then
'                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorInss, ResForn!desc_cd_desconto, "", ValorInss / ValorNFS, ""), Vetor1, TDBGrid1
'                                        ElseIf ResForn!desc_tx_descricao = "CONTRIBUIÇÃO SOCIAL" And ValorCsll > 0 Then
'                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCsll, ResForn!desc_cd_desconto, "", ValorCsll / ValorNFS, ""), Vetor1, TDBGrid1
'                                        ElseIf ResForn!desc_tx_descricao = "COFINS" And ValorCofins > 0 Then
'                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCofins, ResForn!desc_cd_desconto, "", ValorCofins / ValorNFS, ""), Vetor1, TDBGrid1
'                                        End If
'                                        ResForn.MoveNext
'                                        HabilitaBotoes
'                                   Loop
'                                   ResForn.Close
'                                End If
'                                LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
'
'                            Next objSubNode3
'
'                            Set objSubNodeList3 = objSubNode2.selectNodes("//Servico/Valores")
'
'
'                        Next objSubNode2
'
'                        Set objNoInterno = objSubNode1.selectSingleNode("//Servico/Discriminacao")
'                        descricaoItem = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
'
'            'Item da Nota
'                         subInsereRegistroVetor Array(1, 1, descricaoItem, TxtValor.Text, (1 * CCur(TxtValor.Text))), Vetor5, GrdItensNota
'                         LblTotalItens = Format(FunSomaItens, "standard")
'
'                        Set objSubNodeList2 = objSubNode1.selectNodes("//Tomador//IdentificacaoTomador//CpfCnpj")
'
'                        For Each objSubNode2 In objSubNodeList2
'
'                            Set objNoInterno = objSubNode2.selectSingleNode("Cnpj")
'
'                            'Fornecedor
'                            DatFornecedor.Recordset.MoveFirst
'                            Achou = False
'                                While Not DatFornecedor.Recordset.EOF And Achou = False
'
'                                    If Replace(Replace(Replace(DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value, ".", ""), "/", ""), "-", "") = objNoInterno.Text Then
'                                        CboFornecedor.BoundText = DatFornecedor.Recordset.Fields("focl_cd_forncli").Value
'                                        Achou = True
'                                    End If
'
'                                    DatFornecedor.Recordset.MoveNext
'
'                                Wend
'
'                        Next objSubNode2
'
'                        If Not (Achou = True) Then
'                        MsgBox "A operação será interrompida. O fornecedor não foi encontrado.", vbCritical, "ATENÇÃO"
'                        cmdNovo_Click
'                        Exit Sub
'
'                        End If
'
'
'                        Achou = False
'
'                        'Duplicata
'                        Banco = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "Nº") + 1), 2, 4))
'                        Agencia = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "AG.") + 2), 2, 5))
'                        Conta = Mid(Trim(Mid(descricaoItem, InStr(1, descricaoItem, "C.C") + 4)), 1, 5)
'
'                        DatContaCorrente.Recordset.MoveFirst
'                         While Not DatContaCorrente.Recordset.EOF And Achou = False
'
'                            If DatContaCorrente.Recordset.Fields("banc_cd_codigo").Value = Banco And DatContaCorrente.Recordset.Fields("coco_cd_agencia").Value = Agencia And DatContaCorrente.Recordset.Fields("coco_tx_conta").Value = Conta Then
'                                TabNotasFiscais.Tab = 1
'                                PrepararInsercao
'                                CboCCorrente2.Text = DatContaCorrente.Recordset.Fields("DESCCOMBO").Value
'                                CboTipoPagto2.Text = "Crédito em Conta"
'                                CmdConfirmaduplicata_Click
'                                TabNotasFiscais.Tab = 0
'                                Achou = True
'                            End If
'
'                            DatContaCorrente.Recordset.MoveNext
'
'                        Wend
'
'                        'Apropriação
'                        If Not DatContrato.Recordset.EOF Then
'                            DatContrato.Recordset.MoveFirst
'                        End If
'
'
'                        Achou = False
'
'                        While Not DatContrato.Recordset.EOF And Achou = False
'
'                            If Replace(DatContrato.Recordset.Fields("cofa_tx_contrato").Value, ".", "") = Replace(Replace(Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "INST. CONTRATUAL:") + 18), 1, 17)), ".", ""), Chr(10), "") Then
'                                CboContrato.BoundText = DatContrato.Recordset.Fields("cofa_cd_Codigo").Value
'                                If Not IsNull(DatContrato.Recordset.Fields("cere_cd_estruturado")) Then
'                                    MskPcr.PromptInclude = False
'                                    MskPcr.Text = DatContrato.Recordset.Fields("cere_cd_estruturado").Value
'                                    MskPcr.PromptInclude = True
'                                    MskPcr_LostFocus
'                                End If
'                                Achou = True
'                            End If
'
'                            DatContrato.Recordset.MoveNext
'
'                        Wend
'
'                    Next objSubNode1
'
'                Next objNode
                
'
'   Novo layout do XML da prefeitura de Cubatão
'   -----------------------------------------------------------------------
'
                'Identificador
                CboIdentificador2.BoundText = "9"

                Set objNodeList = xmlDoc.selectNodes("//tbnfd/nfdok/NewDataSet/NOTA_FISCAL")
                
                '
                ' - Para cada NF (1º nível de identação do XML)
                ' -------------------------------------------------------------
                For Each objNode In objNodeList

                    'Fornecedor / tomador do serviço (?)
                    Set objNoInterno = objNode.selectSingleNode("//ClienteCNPJCPF")
                
                    DatFornecedor.Recordset.MoveFirst
                    
                    Achou = False
                    
                    While Not DatFornecedor.Recordset.EOF And Achou = False
                        
                        ' Alterado para resolver situação em que o CNPJ vem editado
                        'If Replace(Replace(Replace(DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value, ".", ""), "/", ""), "-", "") = objNoInterno.Text Then
                        If Replace(Replace(Replace(DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value, ".", ""), "/", ""), "-", "") = Replace(Replace(Replace(objNoInterno.Text, ".", ""), "/", ""), "-", "") Then
                            CboFornecedor.BoundText = DatFornecedor.Recordset.Fields("focl_cd_forncli").Value
                            Achou = True
                        End If
            
                        DatFornecedor.Recordset.MoveNext
            
                    Wend
                
                    If Not (Achou = True) Then
                        MsgBox "A operação será interrompida. O fornecedor não foi encontrado.", vbCritical, "ATENÇÃO"
                        cmdNovo_Click
                        Exit Sub
                    End If
                    
                    'Emissão
                    Set objNoInterno = objNode.selectSingleNode("//DataEmissao")
                    DtpEmissao.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))

                    'Observação
                    Set objNoInterno = objNode.selectSingleNode("//Observacao")
                    TxtObservacao.Text = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                    
                    'Valor da Nota
                    Set objNoInterno = objNode.selectSingleNode("//ValorTotalNota")
                    ValorNFS = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                    TxtValor.Text = Format(ValorNFS, "standard")
                    
                    'Valor do PIS
                    Set objNoInterno = objNode.selectSingleNode("//Pis")
                    ValorPis = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                    
                    'Valor INSS
                    Set objNoInterno = objNode.selectSingleNode("//Inss")
                    ValorInss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                    
                    'Valor CSLL
                    Set objNoInterno = objNode.selectSingleNode("//Csll")
                    ValorCsll = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                    
                    'Valor IRRF
                    Set objNoInterno = objNode.selectSingleNode("//Irrf")
                    ValorIr = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                    
                    'Valor ISS
                    Set objNoInterno = objNode.selectSingleNode("//ISSQNCliente")
                    ValorIss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                    
'                    'Aliquota ISS
'                    Set objNoInterno = objNode.selectSingleNode("//AliquotaImpostoAprox")
'                    AliquotaIss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                    
                    'Valor COFINS
                    Set objNoInterno = objNode.selectSingleNode("//Cofins")
                    ValorCofins = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                    
                    
                    Set objSubNodeList1 = objNode.selectNodes("//ITENS")
                    
                    '
                    ' - Para cada item da NF (?)
                    ' ---------------------------------------------------------
                    For Each objSubNode1 In objSubNodeList1
                    
                        Set objNoInterno = objSubNode1.selectSingleNode("//ImpostoRetido")
                        IssRetido = IIf(Not objNoInterno Is Nothing, IIf(objNoInterno.Text = "true", "1", ""), "")

                        'Aliquota ISS
                        Set objNoInterno = objNode.selectSingleNode("//Aliquota")
                        AliquotaIss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                        
                        Set objNoInterno = objSubNode1.selectSingleNode("//Servico")
                        descricaoItem = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                    
                        'Descontos & Impostos
                        Set ResForn = New ADODB.Recordset

                        SubQOpenRecordset ResForn, "SELECT DescontosImpostos.desc_cd_desconto, DescontosImpostos.desc_tx_descricao,DescontosImpostos.desc_tx_diarecolhimento,DescontosImpostos.desc_tx_tipobase, DescontosImpostos.desc_tx_fonte, DescontosImpostos.desc_vl_taxa, DescontosImpostos.desc_tx_tipo  FROM DescontosImpostos where descontosimpostos.desc_tx_fonte = 'S'", "Estatico"
                        
                        
                        'AliquotaImpostoAprox
                        If Not (ResForn.BOF And ResForn.EOF) Then
                        
                            ResForn.MoveFirst
                            Do While Not ResForn.EOF
                            
                                If ResForn!desc_tx_descricao = "PIS" And ValorPis > 0 Then
                                    subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorPis, ResForn!desc_cd_desconto, "", ValorPis / ValorNFS, ""), Vetor1, TDBGrid1
                                ElseIf ResForn!desc_tx_descricao = "ISS CUBATAO" And ResForn!desc_vl_taxa = AliquotaIss And ValorIss > 0 And IssRetido = "1" Then
                                    subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIss, ResForn!desc_cd_desconto, "", ValorIss / ValorNFS, ""), Vetor1, TDBGrid1
                                ElseIf ResForn!desc_tx_descricao = "IRRF" And ValorIr > 0 Then
                                    subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIr, ResForn!desc_cd_desconto, "", ValorIr / ValorNFS, ""), Vetor1, TDBGrid1
                                ElseIf ResForn!desc_tx_descricao = "INSS" And ValorInss > 0 Then
                                    subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorInss, ResForn!desc_cd_desconto, "", ValorInss / ValorNFS, ""), Vetor1, TDBGrid1
                                ElseIf ResForn!desc_tx_descricao = "CONTRIBUIÇÃO SOCIAL" And ValorCsll > 0 Then
                                     subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCsll, ResForn!desc_cd_desconto, "", ValorCsll / ValorNFS, ""), Vetor1, TDBGrid1
                                ElseIf ResForn!desc_tx_descricao = "COFINS" And ValorCofins > 0 Then
                                     subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCofins, ResForn!desc_cd_desconto, "", ValorCofins / ValorNFS, ""), Vetor1, TDBGrid1
                                End If
                                
                                ResForn.MoveNext
                                
                                HabilitaBotoes
                                 
                            Loop
                            
                            ResForn.Close
                           
                        End If
                        
                        LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
        
                    Next objSubNode1

                    subInsereRegistroVetor Array(1, 1, descricaoItem, TxtValor.Text, (1 * CCur(TxtValor.Text))), Vetor5, GrdItensNota
                    LblTotalItens = Format(FunSomaItens, "standard")
                                        
                    'Dados de conta bancária (?)
                    Achou = False

                    Banco = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "Nº") + 1), 2, 4))
                    Agencia = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "AG.") + 2), 2, 5))
                    Conta = Mid(Trim(Mid(descricaoItem, InStr(1, descricaoItem, "C.C") + 4)), 1, 5)

                    DatContaCorrente.Recordset.MoveFirst
                    
                    While Not DatContaCorrente.Recordset.EOF And Achou = False
                    
                        If DatContaCorrente.Recordset.Fields("banc_cd_codigo").Value = Banco And DatContaCorrente.Recordset.Fields("coco_cd_agencia").Value = Agencia And DatContaCorrente.Recordset.Fields("coco_tx_conta").Value = Conta Then
                            TabNotasFiscais.Tab = 1
                            PrepararInsercao
                            CboCCorrente2.Text = DatContaCorrente.Recordset.Fields("DESCCOMBO").Value
                            CboTipoPagto2.Text = "Crédito em Conta"
                            CmdConfirmaduplicata_Click
                            TabNotasFiscais.Tab = 0
                            Achou = True
                        End If
                    
                       DatContaCorrente.Recordset.MoveNext
                    
                    Wend

                    'Apropriação
                    Achou = False
                    
                    If Not DatContrato.Recordset.EOF Then
                        DatContrato.Recordset.MoveFirst
                    End If
                    
                    While Not DatContrato.Recordset.EOF And Achou = False

                        If Replace(DatContrato.Recordset.Fields("cofa_tx_contrato").Value, ".", "") = Replace(Replace(Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "INST. CONTRATUAL:") + 18), 1, 17)), ".", ""), Chr(10), "") Then
                            CboContrato.BoundText = DatContrato.Recordset.Fields("cofa_cd_Codigo").Value
                            If Not IsNull(DatContrato.Recordset.Fields("cere_cd_estruturado")) Then
                                MskPcr.PromptInclude = False
                                MskPcr.Text = DatContrato.Recordset.Fields("cere_cd_estruturado").Value
                                MskPcr.PromptInclude = True
                                MskPcr_LostFocus
                            End If
                            Achou = True
                        End If

                        DatContrato.Recordset.MoveNext

                    Wend
                
                Next objNode
                
            ElseIf CboOrigem.Text = "MOSSORO" Then
            
                 'Identificador
                CboIdentificador2.BoundText = "74"

                Set objNodeList = xmlDoc.selectNodes("//ConsultarNfseResposta/ListaNfse/CompNfse/Nfse/InfNfse")
                    
                For Each objNode In objNodeList
                   
                    'Emissão
                    Set objNoInterno = objNode.selectSingleNode("//DataEmissao")
                    DtpEmissao.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    
                    'Observação
                    'Set objNoInterno = objNode.selectSingleNode("//OutrasInformacoes")
                    'TxtObservacao.Text = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                    
                     'Set objNoInterno = objNode.selectSingleNode("//Competencia")
                     'DtpEntrada.Value = IIf(Not objNoInterno Is Nothing, Format$(CDate(Mid(objNoInterno.Text, 1, 10)), "DD/MM/YY"), Format$(Now, "DD/MM/YY"))
                    

                    Set objSubNodeList1 = objNode.selectNodes("//Servico")
                    
                    For Each objSubNode1 In objSubNodeList1
                        
                        Set objSubNodeList2 = objSubNode1.selectNodes("//Servico/s01:Valores")
                        
                        For Each objSubNode2 In objSubNodeList2
                        
                            Set objNoInterno = objSubNode2.selectSingleNode("IssRetido")
                            IssRetido = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                        
                            Set objSubNodeList3 = objSubNode2.selectNodes("//s01:Valores")
                    
                            For Each objSubNode3 In objSubNodeList3
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorServicos")
                                ValorNFS = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                'Valor da Nota
                                TxtValor.Text = Format(ValorNFS, "standard")
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorPis")
                                ValorPis = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                'Set objNoInterno = objSubNode3.selectSingleNode("ValorInss")
                                'ValorInss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorCsll")
                                ValorCsll = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorIr")
                                ValorIr = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorIss")
                                ValorIss = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                
                                Set objNoInterno = objSubNode3.selectSingleNode("ValorCofins")
                                ValorCofins = IIf(Not objNoInterno Is Nothing, CDbl(Replace(objNoInterno.Text, ".", ",")), 0)
                                Set ResForn = New ADODB.Recordset
                                
                                'Descontos Impostos
                                SubQOpenRecordset ResForn, "SELECT DescontosImpostos.desc_cd_desconto, DescontosImpostos.desc_tx_descricao,DescontosImpostos.desc_tx_diarecolhimento,DescontosImpostos.desc_tx_tipobase, DescontosImpostos.desc_tx_fonte, DescontosImpostos.desc_vl_taxa, DescontosImpostos.desc_tx_tipo  FROM DescontosImpostos where descontosimpostos.desc_tx_fonte = 'S'", "Estatico"
                                If Not (ResForn.BOF And ResForn.EOF) Then
                                    ResForn.MoveFirst
                                   Do While Not ResForn.EOF
                                        
                                        If ResForn!desc_tx_descricao = "PIS" And ValorPis > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorPis, ResForn!desc_cd_desconto, "", ValorPis / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "ISS MOSSORO" And ValorIss > 0 And IssRetido = "1" Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIss, ResForn!desc_cd_desconto, "", ValorIss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "IRRF" And ValorIr > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorIr, ResForn!desc_cd_desconto, "", ValorIr / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "INSS" And ValorInss > 0 Then
                                            subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorInss, ResForn!desc_cd_desconto, "", ValorInss / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "CONTRIBUIÇÃO SOCIAL" And ValorCsll > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCsll, ResForn!desc_cd_desconto, "", ValorCsll / ValorNFS, ""), Vetor1, TDBGrid1
                                        ElseIf ResForn!desc_tx_descricao = "COFINS" And ValorCofins > 0 Then
                                             subInsereRegistroVetor Array(ResForn!desc_tx_descricao, Format$(DtpEmissao.Value, "DD/MM/YY"), ValorCofins, ResForn!desc_cd_desconto, "", ValorCofins / ValorNFS, ""), Vetor1, TDBGrid1
                                        End If
                                        ResForn.MoveNext
                                        HabilitaBotoes
                                   Loop
                                   ResForn.Close
                                End If
                                LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
                        
                            Next objSubNode3
                            
                            Set objSubNodeList3 = objSubNode2.selectNodes("//Servico/s01:Valores")
                                                       
                    
                        Next objSubNode2

                        Set objNoInterno = objSubNode1.selectSingleNode("//Servico/Discriminacao")
                        descricaoItem = IIf(Not objNoInterno Is Nothing, objNoInterno.Text, "")
                        
            'Item da Nota
                         subInsereRegistroVetor Array(1, 1, descricaoItem, TxtValor.Text, (1 * CCur(TxtValor.Text))), Vetor5, GrdItensNota
                         LblTotalItens = Format(FunSomaItens, "standard")

                        Set objSubNodeList2 = objSubNode1.selectNodes("//s01:TomadorServico//IdentificacaoTomador//CpfCnpj")

                        For Each objSubNode2 In objSubNodeList2

                            Set objNoInterno = objSubNode2.selectSingleNode("Cnpj")
                            
                            'Fornecedor
                            DatFornecedor.Recordset.MoveFirst
                            Achou = False
                                While Not DatFornecedor.Recordset.EOF And Achou = False

                                    If Replace(Replace(Replace(DatFornecedor.Recordset.Fields("focl_tx_CgcCpf").Value, ".", ""), "/", ""), "-", "") = objNoInterno.Text Then
                                        CboFornecedor.BoundText = DatFornecedor.Recordset.Fields("focl_cd_forncli").Value
                                        Achou = True
                                    End If

                                    DatFornecedor.Recordset.MoveNext

                                Wend

                        Next objSubNode2
                        
                        If Not (Achou = True) Then
                        MsgBox "A operação será interrompida. O fornecedor não foi encontrado.", vbCritical, "ATENÇÃO"
                        cmdNovo_Click
                        Exit Sub
                        
                        End If
                        
                            
                        Achou = False

                        'Duplicata
                        Banco = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "Nº") + 1), 2, 4))
                        Agencia = Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "AG.") + 2), 2, 5))
                        Conta = Mid(Trim(Mid(descricaoItem, InStr(1, descricaoItem, "C.C") + 4)), 1, 5)
                        
                        DatContaCorrente.Recordset.MoveFirst
                         While Not DatContaCorrente.Recordset.EOF And Achou = False
                        
                            If DatContaCorrente.Recordset.Fields("banc_cd_codigo").Value = Banco And DatContaCorrente.Recordset.Fields("coco_cd_agencia").Value = Agencia And DatContaCorrente.Recordset.Fields("coco_tx_conta").Value = Conta Then
                                TabNotasFiscais.Tab = 1
                                PrepararInsercao
                                CboCCorrente2.Text = DatContaCorrente.Recordset.Fields("DESCCOMBO").Value
                                CboTipoPagto2.Text = "Crédito em Conta"
                                CmdConfirmaduplicata_Click
                                TabNotasFiscais.Tab = 0
                                Achou = True
                            End If
                            
                            DatContaCorrente.Recordset.MoveNext
                            
                        Wend
                        
                        'Apropriação
                        If Not DatContrato.Recordset.EOF Then
                            DatContrato.Recordset.MoveFirst
                        End If
                        
                        
                        Achou = False

                        While Not DatContrato.Recordset.EOF And Achou = False
    
                            If Replace(DatContrato.Recordset.Fields("cofa_tx_contrato").Value, ".", "") = Replace(Replace(Trim(Mid(Mid(descricaoItem, InStr(1, descricaoItem, "INST. CONTRATUAL:") + 18), 1, 17)), ".", ""), Chr(10), "") Then
                                CboContrato.BoundText = DatContrato.Recordset.Fields("cofa_cd_Codigo").Value
                                If Not IsNull(DatContrato.Recordset.Fields("cere_cd_estruturado")) Then
                                    MskPcr.PromptInclude = False
                                    MskPcr.Text = DatContrato.Recordset.Fields("cere_cd_estruturado").Value
                                    MskPcr.PromptInclude = True
                                    MskPcr_LostFocus
                                End If
                                Achou = True
                            End If

                            DatContrato.Recordset.MoveNext

                        Wend

                    Next objSubNode1

                Next objNode
            End If
        End If
End Sub

Private Sub CmdConfItem_Click()
    
    Dim XLF_TOTALITENS As Currency
    Dim XLI_CODITEM As Integer
    
    XLF_TOTALITENS = funSomaColuna(Vetor5, 4)
    If TxtQtdItem.Text = "" Or TxtDescricaoItem.Text = "" Or TxtValorItem.Text = "" Then
        MsgBox "É obrigatório o preenchimento de todos os campos.", vbCritical, "ATENÇÃO"
        Exit Sub
    End If
    
'MODIFICACAO #1
'AUTOR: EVERALDO
'DATA: 05/09/12
'COMENTARIO: As linhas abaixo foram comentadas para que se possa inserir um item zerado.
'Isso é relevante quando é preciso emitir uma nf complementar de inss de uma reteção
'de uma nota anterior que não foi feita na data correta
'    If CCur(TxtValorItem.Text) <= 0 Then
'      MsgBox "O valor do item não pode ser menor ou igual a zero!", vbCritical, "ATENÇÃO"
'      Exit Sub
'    End If
    
    If XLT_ITENS = "A" Then
        If CCur(TxtValor.Text) < (XLF_TOTALITENS - CCur(GrdItensNota.Columns("Valor Total")) + CInt(TxtQtdItem.Text) * CDbl(TxtValorItem.Text)) Then
            MsgBox "A soma dos itens excedeu o valor total da Nota Fiscal!", vbCritical, "ATENÇÃO"
            TxtValorItem.SetFocus
            Exit Sub
        Else
            Vetor5(GrdItensNota.Bookmark, 1) = CInt(TxtQtdItem.Text)
            Vetor5(GrdItensNota.Bookmark, 2) = TxtDescricaoItem.Text
            Vetor5(GrdItensNota.Bookmark, 3) = CCur(TxtValorItem.Text)
            Vetor5(GrdItensNota.Bookmark, 4) = CInt(TxtQtdItem.Text) * CDbl(TxtValorItem.Text)
        End If
    Else
        If Vetor5(0, 0) <> Empty Then
            XLI_CODITEM = Vetor5.UpperBound(1) + 2
        Else
            XLI_CODITEM = Vetor5.UpperBound(1) + 1
        End If
        XLF_TOTALITENS = XLF_TOTALITENS + (CCur(TxtValorItem.Text) * CCur(TxtQtdItem.Text))
        If CCur(TxtValor.Text) < XLF_TOTALITENS Then
            MsgBox "A soma dos itens excedeu o valor total da Nota Fiscal!", vbCritical, "ATENÇÃO"
            TxtValorItem.SetFocus
            Exit Sub
        Else
            subInsereRegistroVetor Array(XLI_CODITEM, TxtQtdItem.Text, TxtDescricaoItem.Text, TxtValorItem.Text, (CInt(TxtQtdItem.Text) * CCur(TxtValorItem.Text))), Vetor5, GrdItensNota
        End If
    End If
    LblTotalItens = Format(FunSomaItens, "standard")
    
    GrdItensNota.Refresh
    GrdItensNota.Enabled = True
    PanItens.Visible = False
    PanItens.Enabled = False
    
    If Vetor5(0, 0) <> Empty Then
        HabilitaBotoes
    Else
        CmdInsItem.Enabled = True
    End If
End Sub

Private Function FunSomaItens() As Currency

Dim XLI_CONT As Integer
Dim XLC_TOTAL As Currency

If Vetor5(0, 0) = Empty Then
  FunSomaItens = 0
Else
  For XLI_CONT = 0 To Vetor5.Count(1) - 1
    XLC_TOTAL = XLC_TOTAL + Vetor5(XLI_CONT, 4)
  Next
  FunSomaItens = XLC_TOTAL
End If

End Function

Private Sub CmdDesistir_Click()
    If XFormulario = "TelaNotasFiscais" Then
        If Not FunTabelaVazia(TelaNotasFiscais.Adodc1) Then
          'TelaNotasFiscais.Adodc1.Recordset.CancelUpdate
          TelaNotasFiscais.CmdAlterar.Enabled = True
          TelaNotasFiscais.CmdExcluir.Enabled = True
          TelaNotasFiscais.CmdImprimir.Enabled = True
          TelaNotasFiscais.CmdOrdem.Enabled = True
          TelaNotasFiscais.CmdCopiar.Enabled = True
          'TelaNotasFiscais.CmdProcPagto.Enabled = True
          TelaNotasFiscais.CmdRecibo.Enabled = True
          TelaNotasFiscais.CmdSair.Enabled = True
        End If
    ElseIf XFormulario = "TelaDuplicatas" Then
        TelaDuplicatas.Adodc1.Recordset.CancelUpdate
    ElseIf XFormulario = "TelaFatura" Then
        '#TelaFatura.Adodc1.Recordset.CancelUpdate
    End If
    chbExibirContratosInativos.Value = 0
    Unload Me
End Sub

Private Sub CmdExcItem_Click()
    Dim XLI_POSICAO As Integer 'Guarda o código do item que será excluído

    DesabilitaBotoes
    GrdItensNota.Enabled = False
    
    XLI_POSICAO = CInt(GrdItensNota.Columns("Cód. Item"))
   
    If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then
        subRemoveRegistroVetor Vetor5, GrdItensNota
    End If

    While Not GrdItensNota.EOF
        If GrdItensNota.Columns("Cód. Item") <> "" Then
            If CInt(GrdItensNota.Columns("Cód. Item")) <> XLI_POSICAO - 1 Then
                GrdItensNota.Columns("Cód. Item") = CInt(GrdItensNota.Columns("Cód. Item")) - 1
            End If
        End If
        GrdItensNota.MoveNext
    Wend
    
    LblTotalItens = Format(FunSomaItens(), "standard")
    GrdItensNota.Refresh
    
    If Vetor5(0, 0) <> Empty Then
        HabilitaBotoes
    Else
        CmdInsItem.Enabled = True
    End If
    GrdItensNota.Enabled = True
End Sub

Private Sub CmdExcluiDesconto_Click()
    Dim Houve_Erro As Integer
    
    If TabNotasFiscais.Tab = 2 Then
        Houve_Erro = False
            
        DesabilitaBotoes
        TDBGrid1.Enabled = False
        If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
           subRemoveRegistroVetor Vetor1, TDBGrid1
           If Vetor1(0, 0) <> Empty Then
             HabilitaBotoes
             LblValorLiquido1.Caption = (TxtValor.Text - (funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)))
           Else
             CmdInsereDesconto.Enabled = True
             LblValorLiquido1.Caption = (TxtValor.Text - CDbl(TxtDevolucao.Text))
           End If
           TDBGrid1.Enabled = True
        Else
           HabilitaBotoes
        End If
        Exit Sub
    End If
    
RotuloErro:
    Houve_Erro = True
    funTrataErros (ComMensagem)
    Resume Next
End Sub

Private Sub CmdExcluiduplicata_Click()
    Dim Houve_Erro As Integer
    Dim ValorExcluido As Double

    If TabNotasFiscais.Tab = 1 Then
        Houve_Erro = False
         
        DesabilitaBotoes
        
        TDBGrid2.Enabled = False
        
        If TDBGrid2.Columns("Status") = "Realizado" Then
             MsgBox "A duplicata não pode ser apagada porque já foi realizada.", vbCritical + vbOKOnly, "ATENÇÃO"
             HabilitaBotoes
             Exit Sub
        End If
        If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
             ValorExcluido = TDBGrid2.Columns("Valor").Value
             subRemoveRegistroVetor Vetor2, TDBGrid2
        End If
        
        If Vetor2(0, 0) <> Empty Then
            HabilitaBotoes
        Else
            CmdInsereduplicata.Enabled = True
        End If
        
        LblValorTotal.Caption = Format(XLF_VALORTOTALDUPLICATA - ValorExcluido, "standard")
        XLF_VALORTOTALDUPLICATA = LblValorTotal.Caption
        TDBGrid2.Enabled = True
        
        Exit Sub
    End If

RotuloErro:
    Houve_Erro = True
    funTrataErros (ComMensagem)
    Resume Next
End Sub

Private Function FunVerificaItens() As Boolean

Dim XLI_CONT As Integer
Dim XLF_TOTAL As Double

FunVerificaItens = True

If Vetor5(0, 0) = Empty Then
  MsgBox "Não foi cadastrado nenhum ítem para esta nota!", vbCritical, "ATENÇÃO"
  FunVerificaItens = False
Else
  For XLI_CONT = 0 To Vetor5.Count(1) - 1
    XLF_TOTAL = XLF_TOTAL + Vetor5(XLI_CONT, 4)
  Next
  
  If Format(XLF_TOTAL, "standard") <> Format(TxtValor.Text, "standard") Then
    MsgBox "O total dos itens é diferente do total da nota!", vbCritical, "ATENÇÃO"
    FunVerificaItens = False
  End If
  
End If

End Function

Public Sub SalvarArquivo(Tipo As String, CodigoNotaFiscal As Variant, sFilename As String)
    
        Dim XLO_RS As ADODB.Recordset
        
        Dim file_num As String
        Dim file_length As Long
        Dim bytes() As Byte
        Dim num_blocks As Long
        Dim left_over As Long
        Dim block_num As Long
        
        On Error GoTo ErrHandler
    
        Conexao.Execute "DELETE FROM DocumentosNotasFiscais WHERE dono_tx_tipodocumento = '" & Tipo & "' AND nofi_cd_notafiscal = " & CStr(CodigoNotaFiscal)
        
        SubQOpenRecordset XLO_RS, "SELECT * FROM DocumentosNotasFiscais WHERE nofi_cd_notafiscal = " & -1, Dinamico
        XLO_RS.AddNew
        
        XLO_RS("nofi_cd_notafiscal") = CLng(CStr(CodigoNotaFiscal))
        
    
        file_num = FreeFile
        Open sFilename For Binary Access Read As #file_num
       
        file_length = LOF(file_num)
       
        If file_length > 0 Then
            num_blocks = file_length / BLOCK_SIZE
            left_over = file_length Mod BLOCK_SIZE
           
            XLO_RS("dono_vl_tamanho") = file_length
           
            ReDim bytes(BLOCK_SIZE)
            For block_num = 1 To num_blocks
                Get #file_num, , bytes()
                XLO_RS("dono_im_documento").AppendChunk bytes()
                
            Next block_num
           
            If left_over > 0 Then
                ReDim bytes(left_over)
                Get #file_num, , bytes()
                XLO_RS("dono_im_documento").AppendChunk bytes()
            End If
           
            Close #file_num
        End If
       
        XLO_RS!dono_tx_tipodocumento = Tipo
        XLO_RS.Update
       
       
        Exit Sub
ErrHandler:
        Debug.Print Err.Description
        Err.Clear
        'Resume Next
        Exit Sub
    End Sub

Private Sub CmdGravar_Click()

    Dim Sql As String
    Dim XStatus As String
    Dim XSerie As String
    Dim ResNF As Object
    Dim x As Byte
    Dim XNumDoc As String
    Dim XCodDupl As String
    Dim ResFat As Object
    Dim ResFormulario As Object
    Dim DataVencimento As Date
    Dim XLT_DOCPAGREC As String
    Dim ChaveTemp As Variant
    Dim XLT_INSERIRTEMP As String
    Dim XLO_CHECAR As ADODB.Recordset  'Buscar campos de outras tabelas
    Dim RESFAT2 As ADODB.Recordset
    Dim XLD_TOTALDUPLICATAS As Double
    Dim Cont As Integer
    
    On Error GoTo TrataErro
    
    If FunVerificaItens = False Then
      Exit Sub
    End If
    
    '***************CONTABILIDADE - COMPOSIÇÃO DE DUPLICATA - QUANDO DA ALTERAÇÃO ***********
    'Se o usuário abrisse esse form para consultar a nota e gravasse sem confirma as duplicatas
    'o valor da parcela era lançado na contabilidade. Deve-se então, varrer o vetor para confirmar a contabilização
    
        If XInserir = "A" Then
            For x = 0 To Vetor2.UpperBound(1)
                If XFB_PROVISIONA = False Then 'se já foi definido para provisionar não precisa continuar a pesquisa
                    If IsDate(Vetor2(x, 10)) Then
                        If Month(CDate(Vetor2(x, 10))) = Month(DtpEntrada.Value) Then
                            If XGI_QTDDIASPROVISAO <> 0 Then
                                If ((CDate(Vetor2(x, 10)) - DtpEntrada.Value) >= XGI_QTDDIASPROVISAO) Then
                                    XFB_PROVISIONA = True
                                Else
                                    XFB_PROVISIONA = False
                                    'Verificar se o mês está fechado com base na data de pagto das parcelas
                                    If XGB_PQUALICONT Then  'possui o módulo de contabilidade
                                        If funMesFechado(Vetor2(x, 10)) <> "A" Then
                                            MsgBox "Não é possível cadastrar/alterar a Nota nessa data, pois o mês contábil já foi fechado. " _
                                                + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
                                            Me.MousePointer = vbDefault
                                            CmdGravar.Enabled = True
                                            Exit Sub
                                        End If
                                    End If
                                End If
                            Else
                                XFB_PROVISIONA = False
                                'Verificar se o mês está fechado com base na data de pagto das parcelas
                                If XGB_PQUALICONT Then  'possui o módulo de contabilidade
                                    If funMesFechado(Vetor2(x, 10)) <> "A" Then
                                        MsgBox "Não é possível cadastrar/alterar a Nota nessa data, pois o mês contábil já foi fechado. " _
                                            + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
                                        Me.MousePointer = vbDefault
                                        CmdGravar.Enabled = True
                                        Exit Sub
                                    End If
                                End If
                            End If
                        Else
                            XFB_PROVISIONA = True
                        End If
                    Else
                        If Month(CDate(Vetor2(x, 1))) = Month(DtpEntrada.Value) Then
                            If XGI_QTDDIASPROVISAO <> 0 Then
                                If ((CDate(Vetor2(x, 1)) - DtpEntrada.Value) >= XGI_QTDDIASPROVISAO) Then
                                    XFB_PROVISIONA = True
                                Else
                                    XFB_PROVISIONA = False
                                End If
                            Else
                                XFB_PROVISIONA = False
                            End If
                        Else
                            XFB_PROVISIONA = True
                        End If
                    End If
                Else
                    x = Vetor2.UpperBound(1)
                End If
            Next
        End If
    
    '****************************************************************************************
    
    '***************CONTABILIDADE*******************
    'Comp ou Realizado, possui o módulo de contabilidade, exporta base provisão, e se pela data é preciso provisionar
    'If CboStatus.Text <> "Previsto" And XGB_PQUALICONT And XGT_TIPOEXPORTACAO = "PC" And XFB_PROVISIONA Then
    If CboStatus.Text <> "Previsto" And XGT_TIPOEXPORTACAO = "PC" And XFB_PROVISIONA Then
        'A variável XLB_PROVISIONA foi incluida p/ verificar se (DtPagRec-DtEntrada) >= XGI_QTDDIASPROVISAO
        If XFB_PROVISIONA Then
            If funMesFechado(DtpEntrada.Value) <> "A" Then
                MsgBox "Não é possível cadastrar/alterar a Nota nessa data, pois o mês contábil já foi fechado. " _
                    + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
                Exit Sub
            Else
                DatFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
                While IsNull(DatFornecedor.Recordset.Fields("plco_cd_ContaCusto")) Or DatFornecedor.Recordset.Fields("plco_cd_ContaCusto") = ""
                    ChaveTemp = Chave
                    If MsgBox("O Cliente não possui Conta Contábil para provisão." _
                        + Chr(13) + "Clique em 'Sim' para cadastrá-la ou 'Não' para sair do cadastro da nota.", vbQuestion + vbYesNo, "ATENÇÃO") = vbNo Then
                        Exit Sub
                    End If
                    Pessoa = DatFornecedor.Recordset.Fields("focl_tx_Tipo")
                    FornClie = DatFornecedor.Recordset.Fields("focl_tx_classe")
                    
                    XFormForn = "FrmNotasFiscais"
                    XLT_INSERIRTEMP = XInserir
                    XInserir = "A"
                    Chave = DatFornecedor.Recordset.Fields("focl_cd_forncli")
                    FrmFornecedores.TxtCgc = DatFornecedor.Recordset.Fields("focl_tx_cgccpf")
                    FrmFornecedores.Show 1
                    Chave = ChaveTemp
                    XInserir = XLT_INSERIRTEMP
                    Set Formulario = FrmNotasFiscais
                    FrmNotasFiscais.DatFornecedor.Refresh
                    FrmNotasFiscais.CboFornecedor.BoundText = XGV_FornNotaFiscal
                    DatFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
                Wend
            End If
        End If
    End If
    
    If ChecarCamposOrelhaPrincipal Then
        TabNotasFiscais.Tab = 0
        Exit Sub
    End If
    
    If ChecarCamposOrelhaSecundaria Then
        TabNotasFiscais.Tab = 2
        Exit Sub
    End If
    
    If ChecarCampoContrato Then
        TabNotasFiscais.Tab = 3
        Exit Sub
    End If
        
    If XDistribuido = "N" And (MskPcr.Text = "" And Mskconta.Text = "") Then
        MsgBox "É necessário realizar Distribuição", vbCritical, "ATENÇÃO"
        Exit Sub
    ElseIf OptDistribuicao.Value = True Then
        If TxtValor.Text <> funSomaColuna(Vetor3, 4) Then
            MsgBox "A soma das distribuições é diferente do valor bruto da Nota!", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    
    If XTipoFatura <> "3" Then
        'Verifica se o total da nota é igual a soma das duplicatas com os descontos ou se alterou o valor da nota
        If VerificaValores Then
            Exit Sub
        End If
    End If
    
    XStatus = funVerificaStatus(CboStatus.ItemData(CboStatus.ListIndex))
    
    If Not ConsistenciaStatus Then Exit Sub
      
    Xtipomov = "E"
    Xdebcred = "C"
     
    If TxtSerie.Text = "" Then
        XSerie = "U"
    Else
        XSerie = TxtSerie.Text
    End If
   
'-------------------------------------------------------------------
    'Definição de XTipoFatura
    If XTipoFatura <> "3" Then
        If EntrouDupl Then
            If Vetor2.UpperBound(1) > 0 Then
                XTipoFatura = 2    '2 - Uma nota para várias duplicatas
            Else
                If Vetor2(0, 0) = Empty Then
                    XTipoFatura = 4        '4 - Falta compor a fatura
                Else
                    XTipoFatura = 1    '1 - Uma nota para uma duplicata
                End If
            End If
        Else
            If XInserir = "I" Then
               XTipoFatura = 4
            ElseIf Vetor2(0, 0) = Empty Then 'Só entra se for Alteração e o vetor de Duplic.estiver vazio
                XTipoFatura = 4
            End If
        End If
    End If
    'O XTipoFatura = 3 será atribuído pela rotina de composição de fatura
    'que significa:  Várias notas para várias duplicatas
'-------------------------------------------------------------------
    'Definir o código da duplicata como "U" para caso de unica e
    '"A" para caso de ser a primeira de uma série
    'If dtpvencparcelaunica.value = "  /  /  " Then (Não funciona se não entrar na orelha)
    If EntrouDupl Then
        If Vetor2.UpperBound(1) > 0 Then
            If Vetor2(0, 0) <> Empty Then
                Vetor2(0, 0) = "A"
            End If
        Else
            If Vetor2(0, 0) <> Empty Then
                Vetor2(0, 0) = "U"
            End If
        End If
    End If

    Conexao.BeginTrans
    If XInserir = "I" Then
        'Abre o banco de Dados
        SubQOpenRecordset ResFormulario, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
        ResFormulario.AddNew
        
        '******Gera Novo nº documento********
        SubQOpenRecordset XLO_CHECAR, "SELECT * FROM Empresas WHERE empr_cd_Empresa = " & PCodEmpresa, Dinamico
            
        XNumDoc = FunNuloVal(XLO_CHECAR!empr_nr_DocQualifats) + 1
        XLO_CHECAR!empr_nr_DocQualifats = (XLO_CHECAR!empr_nr_DocQualifats + 1)
          
        XLO_CHECAR.Update
        XLO_CHECAR.Close
        '************************************
        ResFormulario!nofi_nr_documento = Format(XNumDoc, "0000000000")
        xNumFat = FunPegaGuardaUltimo("F")
    Else    'Alteração
        SubQOpenRecordset ResFormulario, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal = " & Chave, Dinamico
        xNumFat = ResFormulario!nofi_nr_fatura
    End If
  
    If CboContrato.BoundText = "" Then
        MsgBox "Não foi possível realizar operação. O contrato deve ser preenchido", vbCritical, "ATENÇÃO"
        Me.MousePointer = vbDefault
        CmdGravar.Enabled = True
        Exit Sub
    End If
  
    ResFormulario!nofi_dt_emissao = Format$(DtpEmissao.Value, "DD/MM/YY")
    ResFormulario!nofi_tx_tipomov = Xtipomov
    ResFormulario!nofi_tx_status = XStatus
    ResFormulario!focl_cd_forncli = CboFornecedor.BoundText
    ResFormulario!nofi_tx_serie = XSerie
    ResFormulario!tido_cd_TipoDoc = XFL_TIPODOC
    ResFormulario!nofi_dt_entrada = DtpEntrada.Value
    ResFormulario!nofi_tx_historico = FunNulo(CboHistorico.Text)
    ResFormulario!nofi_vl_valor = FunNuloVal(TxtValor.Text)
    ResFormulario!nofi_tx_distribuir = XDistribuido
    ResFormulario!nofi_nr_fatura = xNumFat
    ResFormulario!nofi_tx_tipofatura = XTipoFatura
    ResFormulario!empr_cd_empresa = PCodEmpresa
    ResFormulario!nofi_nr_DocSubstituido = Format(TxtDocSubstituido.Text, "0000000000")
    ResFormulario!cofa_cd_codigo = FunNulo(CboContrato.BoundText)
    
    If TxtObservacao.Text <> "" Then
        ResFormulario!nofi_tx_observacao = TxtObservacao.Text
    Else
        ResFormulario!nofi_tx_observacao = Null
    End If
    
    ResFormulario.Update

    If XInserir = "I" Then
        Chave = ResFormulario!nofi_cd_notafiscal
    End If
               
               
    'Gera descrição de log da operação
    If XInserir = "I" Then
        'Nº de Doc e Nº de Fatura que foi gerado pelo sistema:
        XFM_MATRIZNOTAFISCAL(0, 1) = XNumDoc
        XFM_MATRIZNOTAFISCAL(1, 1) = xNumFat
        
        XFM_MATRIZNOTAFISCAL(2, 1) = Format$(FunNuloVal(TxtValor.Text), "##,##0.00")
        XFM_MATRIZNOTAFISCAL(3, 1) = TxtSerie.Text
        XFM_MATRIZNOTAFISCAL(4, 1) = CboStatus.Text
        XFM_MATRIZNOTAFISCAL(5, 1) = CboFornecedor.Text
        XFM_MATRIZNOTAFISCAL(6, 1) = "NFFS"
        XFM_MATRIZNOTAFISCAL(7, 1) = Format$(DtpEntrada.Value, "DD/MM/YY")
        XFM_MATRIZNOTAFISCAL(8, 1) = Format$(DtpEmissao.Value, "DD/MM/YY")
        XFM_MATRIZNOTAFISCAL(9, 1) = FunNulo(CboHistorico.Text)
        
        If EntSaida = "S" Then XFT_LOG = funCriaDescricaoLog(XFM_MATRIZNOTAFISCAL, CADASTRAR, NOTAFISCAL_PAGAR)
        If EntSaida = "E" Then XFT_LOG = funCriaDescricaoLog(XFM_MATRIZNOTAFISCAL, CADASTRAR, NOTAFISCAL_RECEBER)
    Else
        'Número de fatura original:
        XFM_MATRIZNOTAFISCAL(1, 1) = ResFormulario!nofi_nr_fatura
        XFM_MATRIZPAGAMENTO(0, 1) = ResFormulario!nofi_nr_fatura
        
        'Novos dados da nota:
        XFM_MATRIZNOTAFISCAL(0, 2) = Format(XNumDoc, "0000000000")
        XFM_MATRIZNOTAFISCAL(2, 2) = Format$(FunNuloVal(TxtValor.Text), "##,##0.00")
        XFM_MATRIZNOTAFISCAL(3, 2) = TxtSerie.Text
        XFM_MATRIZNOTAFISCAL(4, 2) = CboStatus.Text
        XFM_MATRIZNOTAFISCAL(5, 2) = CboFornecedor.Text
        XFM_MATRIZNOTAFISCAL(6, 2) = "NFFS"
        XFM_MATRIZNOTAFISCAL(7, 2) = Format$(DtpEntrada.Value, "DD/MM/YY")
        XFM_MATRIZNOTAFISCAL(8, 2) = Format$(DtpEmissao.Value, "DD/MM/YY")
        XFM_MATRIZNOTAFISCAL(9, 2) = FunNulo(CboHistorico.Text)
               
        If EntSaida = "S" Then XFT_LOG = funCriaDescricaoLog(XFM_MATRIZNOTAFISCAL, ALTERAR, NOTAFISCAL_PAGAR)
        If EntSaida = "E" Then XFT_LOG = funCriaDescricaoLog(XFM_MATRIZNOTAFISCAL, ALTERAR, NOTAFISCAL_RECEBER)
    End If
    
    'Guarda o log no vetor XFV_VETORLOG para que ele seja gravado na tabela de Log quando o usuário clicar em Gravar
    XFV_VETORLOG(XFT_CONTADORLOG) = XFT_LOG & IIf(CboContrato.Text <> "", " CONTRATO ID: " & CboContrato.BoundText, "")
    XFT_CONTADORLOG = XFT_CONTADORLOG + 1
              
    ResFormulario.Close
    
    'Atualizar a Nota que está sendo substituida, informando o nº do documento substituto
    If XInserir = "I" And TxtDocSubstituido.Text <> "" Then
        SubQOpenRecordset ResFormulario, "SELECT * FROM NotasFiscais WHERE nofi_nr_documento = '" & Format(TxtDocSubstituido.Text, "0000000000") & "' and empr_cd_empresa = " & PCodEmpresa & "", Dinamico
        
        ResFormulario!nofi_nr_DocSubstituido = Format(XNumDoc, "0000000000")
        
        ResFormulario.Update
        ResFormulario.Close
    End If
              
    'Itens da Nota Fiscal
    If XInserir = "A" Then
        Conexao.Execute "DELETE from ItensNF WHERE nofi_cd_notafiscal = " & Chave
    End If
    If Vetor5(0, 0) <> Empty Then 'And XInserir = "I" Then ??????
        subGravaVetor "ItensNF", "itnf_cd_Codigo, itnf_nr_QtdItens, itnf_tx_Descricao, itnf_vl_Valor, nofi_cd_NotaFiscal", Array("N", "N", "T", "N", "N"), 4, Array(0, 1, 2, 3), "" & Chave & "", Vetor5, GrdItensNota
    End If
              
    'Descontos
    If EntrouDesc Then
        If XInserir = "A" Then
              Conexao.Execute "DELETE from DescontosNF WHERE deen_nr_fatura = " & xNumFat
        End If
        If Vetor1(0, 0) <> Empty Then
            subGravaVetor "DescontosNF", "deen_dt_prevrecolhimento,deen_vl_valor,desc_cd_desconto, deen_tx_Observacao, deen_nr_fatura", Array("D", "N", "N", "T"), 4, Array(1, 2, 3, 6), "" & xNumFat & "", Vetor1, TDBGrid1
        End If
    End If
    
    '***************CONTABILIDADE*******************
    SubQOpenRecordset ResFormulario, "SELECT dupl_vl_Valor,dupl_tx_status,dupl_cd_Duplicata, " & _
            " dupl_tx_DocPagRec, dupl_tx_tipopagrec, dupl_dt_PagRec, coco_cd_codigo, dupl_tx_estorno FROM Duplicatas " & _
            " WHERE dupl_nr_fatura = " & xNumFat & "", Estatico
            
    While Not ResFormulario.EOF
        If ResFormulario!dupl_tx_status = "R" And (IsNull(ResFormulario!dupl_tx_Estorno) Or ResFormulario!dupl_tx_Estorno = "N" Or ResFormulario!dupl_tx_Estorno = "") Then
            'Como o código da duplicata será apagado qdo da gravacao da duplicata,
            'Foi necessário apagar os registros na tabela de lançamento
            'para gravar novos no futuro
            Sql = "SELECT duplicatas.dupl_cd_Duplicata FROM (tipodocumentos " & _
                                " RIGHT JOIN notasfiscais ON tipodocumentos.tido_cd_tipodoc = notasfiscais.tido_cd_tipodoc) " & _
                                " RIGHT JOIN (duplicatas LEFT JOIN consfinrelfinanceirodescacresc ON " & _
                                " duplicatas.dupl_cd_duplicata = consfinrelfinanceirodescacresc.dupl_cd_duplicata) ON " & _
                                " notasfiscais.nofi_nr_fatura = duplicatas.dupl_nr_fatura " & _
                                " WHERE dupl_tx_tipopagrec ='" & ResFormulario!dupl_tx_TipoPagRec & "' and coco_cd_codigo = " & ResFormulario!coco_cd_codigo & " " & _
                                " and dupl_tx_docpagrec= '" & ResFormulario!dupl_tx_DocPagRec & "' and tido_tx_nec='0' and dupl_dt_PagRec = " & FunNuloData(ResFormulario!dupl_dt_pagrec, NomeSgbd) & ""
            
            SubQOpenRecordset RESFAT2, Sql, Estatico
            
            While Not RESFAT2.EOF
                Sql = "DELETE FROM Lancamentos " & _
                    "WHERE lanc_cd_OrigemFin = " & RESFAT2!dupl_cd_Duplicata & " AND " & _
                            "lanc_tx_Origem = 'FD' AND " & _
                            "empr_cd_empresa = " & PCodEmpresa
                Conexao.Execute Sql
                RESFAT2.MoveNext
            Wend
        End If
        ResFormulario.MoveNext
    Wend
    ResFormulario.Close
    '***********************************************
    
    'Duplicatas
    If XInserir = "A" Then
        If Vetor4(0, 0) <> Empty Then
            GravaVetorDuplDescAcresc
        Else
            Conexao.Execute "DELETE from Duplicatas WHERE dupl_nr_fatura = " & xNumFat
            
            XLD_TOTALDUPLICATAS = 0
            TDBGrid2.MoveFirst
            While Not TDBGrid2.EOF
                XLD_TOTALDUPLICATAS = XLD_TOTALDUPLICATAS + CDbl(TDBGrid2.Columns("Valor"))
                TDBGrid2.MoveNext
            Wend
            subGravaVetor "Duplicatas", "dupl_nr_duplicata,dupl_dt_vencimento,dupl_vl_GlosaDevolucao,dupl_vl_valor,dupl_tx_status,dupl_tx_tipopagrec,dupl_tx_docpagrec,dupl_dt_pagrec,coco_cd_codigo,dupl_nr_fatura,dupl_tx_debcred", Array("T", "D", "N", "N", "T", "T", "T", "D", "N", "N", "T"), 9, Array(0, 1, 3, 4, 5, 7, 9, 10, 11), Str(xNumFat) & ",'" & Xdebcred & "'", Vetor2, TDBGrid2
        End If
    End If
    If Vetor2(0, 0) <> Empty And XInserir = "I" Then
        subGravaVetor "Duplicatas", "dupl_nr_duplicata,dupl_dt_vencimento,dupl_vl_GlosaDevolucao,dupl_vl_valor,dupl_tx_status,dupl_tx_tipopagrec,dupl_tx_docpagrec,dupl_dt_pagrec,coco_cd_codigo,dupl_nr_fatura,dupl_tx_debcred", Array("T", "D", "N", "N", "T", "T", "T", "D", "N", "N", "T"), 9, Array(0, 1, 3, 4, 5, 7, 9, 10, 11), Str(xNumFat) & ",'" & Xdebcred & "'", Vetor2, TDBGrid2
    End If
    
    'Distribuição
    If OptDistribuicao.Value = True Then
        If XInserir = "A" Then
            Conexao.Execute "DELETE from Distribuicao WHERE nofi_cd_notafiscal = " & Chave
        End If
        subGravaVetor "Distribuicao", "cere_cd_pcr,plco_cd_conta,dist_vl_GlosaDevolucao,dist_vl_valor,iden_cd_Projeto,nofi_cd_notafiscal", Array("T", "T", "N", "N", "N", "N"), 5, Array(0, 2, 5, 6, 8), "" & Chave & "", Vetor3, TDBGrid3
    Else
        If XInserir = "A" Then
            Conexao.Execute "DELETE from Distribuicao WHERE nofi_cd_notafiscal = " & Chave
        End If
        Sql = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta,dist_vl_valor,dist_vl_GlosaDevolucao,nofi_cd_notafiscal, iden_cd_Projeto) VALUES ('" & DatPcr.Recordset.Fields("cere_cd_pcr") & "','" & DatConta.Recordset.Fields("plco_cd_conta") & "'," & FunNuloVal(FunTrataFloat((IIf(CDbl(TxtValor.Text) - CDbl(TxtDevolucao.Text) > 0, CDbl(TxtValor.Text) - CDbl(TxtDevolucao.Text), XLD_TOTALDUPLICATAS)))) & "," & FunNuloVal(FunTrataFloat(TxtDevolucao.Text)) & "," & Chave & ", " & FunNuloBancoVal(CboIdentificador2.BoundText) & ")"
        Conexao.Execute Sql
    End If
    'Conexao.CommitTrans
    
    '***************CONTABILIDADE*******************
    'Compromissado ou Realizado.Não é Adiantamento nem N. promissória e Exporta p/contabilidade
    If XGT_TIPOEXPORTACAO = "PC" Then  'Exporta base provisão
        'Parte do Caixa para registros provisionados
        SubQOpenRecordset ResFormulario, "SELECT dupl_cd_duplicata, dupl_dt_pagrec, " & _
                        " dupl_tx_Status " & _
                        " FROM Duplicatas WHERE dupl_nr_fatura = " & xNumFat & "", Estatico
        If XFB_PROVISIONA Then
            SubProvisao xNumFat, DtpEntrada.Value
        ElseIf Not XFB_PROVISIONA And XInserir = "A" Then
            'Apagar os Lançamentos contábeis relacionados com a provisão desta NF, caso exista
            Conexao.Execute "DELETE FROM Lancamentos " & _
                                "WHERE lanc_cd_OrigemFin = " & Chave & " AND " & _
                                    " (lanc_tx_Origem = 'FN') AND " & _
                                    "empr_cd_empresa = " & PCodEmpresa
        End If
        While Not ResFormulario.EOF
            If ResFormulario!dupl_tx_status = "R" Then 'Em se tratando de parcela, só contabiliza qdo. realizado
                'se a duplicata está sendo cadastrada como realizada ou se alterou para realizada,
                'não há nenhum problema com a questão de consolidado, porque nesta tela não tem como concolidar.
                'se a duplicata já era realizada e está sendo alterada, também não há problemas,
                'porque nesse caso só estará sendo alterado conta e cr
                'SubBaseCaixaProvisionado ResFormulario!dupl_cd_Duplicata, ResFormulario!dupl_dt_PagRec, False
                SubContabilizarParcela ResFormulario!dupl_cd_Duplicata, ResFormulario!dupl_dt_pagrec, False, False
            End If
            ResFormulario.MoveNext
        Wend
        ResFormulario.Close
    Else 'Exporta base caixa
        SubQOpenRecordset ResFormulario, "SELECT dupl_cd_duplicata, dupl_dt_pagrec, " & _
                    " dupl_tx_Status " & _
                    " FROM Duplicatas WHERE dupl_nr_fatura = " & xNumFat & "", Estatico
        While Not ResFormulario.EOF
            If ResFormulario!dupl_tx_status = "R" Then 'Em se tratando de parcela, só contabiliza qdo. realizado
                'se a duplicata está sendo cadastrada como realizada ou se alterou para realizada,
                'não há nenhum problema com a questão de consolidado, porque nesta tela não tem como concolidar.
                'se a duplicata já era realizada e está sendo alterada, também não há problemas,
                'porque nesse caso só estará sendo alterado conta e cr
                SubContabilizarParcela ResFormulario!dupl_cd_Duplicata, ResFormulario!dupl_dt_pagrec, False, False
            End If
            ResFormulario.MoveNext
        Wend
        ResFormulario.Close
    End If
    '***********************************************
    Conexao.CommitTrans

    If TxtArquivoBM.Caption <> "" Then
        SalvarArquivo "B", Chave, TxtArquivoBM.Caption
    End If
    
    If TxtArquivoRM.Caption <> "" Then
        SalvarArquivo "R", Chave, TxtArquivoRM.Caption
    End If
    
    
    If txtArquivoNF.Caption <> "" Then
        SalvarArquivo "N", Chave, txtArquivoNF.Caption
    End If
    
    If txtArquivoCRISS.Caption <> "" Then
        SalvarArquivo "C", Chave, txtArquivoCRISS.Caption
    End If
    
    If txtArquivoCRINSS.Caption <> "" Then
        SalvarArquivo "I", Chave, txtArquivoCRINSS.Caption
    End If
    
    If XGB_EMAIL Then
        If MsgBox("Alertar por email?", vbYesNo + vbQuestion, "Pergunta") = vbYes Then
            Call subEnviarEmail
        End If
    End If
    
    If XGB_EMAIL Then
        If MsgBox("Deseja enviar por email o Relatório Controle de Faturamento?", vbYesNo + vbQuestion, "Pergunta") = vbYes Then
            Call subEnviarEmailRelatorio
        End If
    End If
    
    
    Dim XLO_RS As ADODB.Recordset
    SubQOpenRecordset XLO_RS, "SELECT * FROM DocumentosNotasFiscais WHERE dono_tx_tipodocumento = 'B' AND nofi_cd_notafiscal = " & Chave, Estatico

    If Not XLO_RS.EOF Then
        CmdVisualizarBM.Enabled = True
    Else
        CmdVisualizarBM.Enabled = False
    End If
    XLO_RS.Close
    
    
    SubQOpenRecordset XLO_RS, "SELECT * FROM DocumentosNotasFiscais WHERE dono_tx_tipodocumento = 'R' AND nofi_cd_notafiscal = " & Chave, Estatico

    If Not XLO_RS.EOF Then
        CmdVisualizarRM.Enabled = True
    Else
        CmdVisualizarRM.Enabled = False
    End If
    XLO_RS.Close
    
    SubQOpenRecordset XLO_RS, "SELECT * FROM DocumentosNotasFiscais WHERE dono_tx_tipodocumento = 'N' AND nofi_cd_notafiscal = " & Chave, Estatico
    If Not XLO_RS.EOF Then
        CmdVisualizarNF.Enabled = True
    Else
        CmdVisualizarNF.Enabled = False
    End If
    XLO_RS.Close
    
    SubQOpenRecordset XLO_RS, "SELECT * FROM DocumentosNotasFiscais WHERE dono_tx_tipodocumento = 'C' AND nofi_cd_notafiscal = " & Chave, Estatico
    If Not XLO_RS.EOF Then
        CmdVisualizarCRISS.Enabled = True
    Else
        CmdVisualizarCRISS.Enabled = False
    End If
    XLO_RS.Close
    
    SubQOpenRecordset XLO_RS, "SELECT * FROM DocumentosNotasFiscais WHERE dono_tx_tipodocumento = 'I' AND nofi_cd_notafiscal = " & Chave, Estatico
    If Not XLO_RS.EOF Then
        CmdVisualizarCRINSS.Enabled = True
    Else
        CmdVisualizarCRINSS.Enabled = False
    End If
    XLO_RS.Close
    
    Set XLO_RS = Nothing
    
   
   
    '***************************** GRAVA LOG NO BANCO **********************************
    Dim aux As Integer
    Dim inicioLog As String
    Dim fimLog As String
    
    For Cont = 0 To (XFT_CONTADORLOG - 1)
        XFT_LOG = XFV_VETORLOG(Cont)
        
        'No caso de cadastro de nota fiscal, insere o número da nota fiscal gerado
        If XInserir = "I" Then
            aux = InStr(1, XFT_LOG, "NOTA FISCAL:", vbTextCompare)
            If aux > 0 Then
                aux = aux + 12
                inicioLog = Mid(XFT_LOG, 1, aux) + XNumDoc
                fimLog = Mid(XFT_LOG, aux, Len(XFT_LOG) - aux)
                XFT_LOG = inicioLog + fimLog
            End If
        End If
        
        If EntSaida = "E" Then Call subRegistraLog("TelaNotasFiscais", "2", XFT_LOG)
        If EntSaida = "S" Then Call subRegistraLog("TelaNotasFiscais", "1", XFT_LOG)
    Next
    
    '************************** FIM GRAVA LOG NO BANCO **********************************
   
    '***************************************************************************************
    '*
    '*          NAO MUDE A POSICAO DO BLOCO ABAIXO ABAIXO
    '*          ESSE BLOCO DEVE SER A ULTIMA EXECUCAO DA SUB.
    '*          NADA MAIS DEVE SER EXECUTADO DEPOIS DO DESSE BLOCO POR CAUSA DO
    '*          UNLOAD ME DENTRO DO CmdDesistir_Click
    '*
    '*
    '*          INICIO BLOCO
    '***************************************************************************************
    If XInserir = "A" Then
        If CmdNovo.Enabled = False Then
            Call CmdDesistir_Click
        End If
    Else
        XInserir = "A"
        CmdNovo.Enabled = True
        
        If Not EntrouDesc Then
            Sql = "SELECT DescontosNF.*,DescontosImpostos.desc_tx_descricao, (DescontosNF.deen_vl_valor / NotasFiscais.nofi_vl_valor) ValorPercentual FROM DescontosNF LEFT JOIN DescontosImpostos ON DescontosNF.desc_cd_desconto = DescontosImpostos.desc_cd_desconto INNER JOIN NotasFiscais ON NotasFiscais.nofi_nr_fatura = DescontosNF.deen_nr_fatura WHERE DescontosNF.deen_nr_fatura = " & NFatura
            subCarregaVetor Sql, Array("desc_tx_descricao", "deen_dt_prevrecolhimento", "deen_vl_valor", "desc_cd_desconto", "deen_nr_fatura", "ValorPercentual", "deen_tx_Observacao"), Vetor1, TDBGrid1
        End If
        Sql = "SELECT DuplDescAcresc.* from DuplDescAcresc LEFT JOIN Duplicatas ON Duplicatas.dupl_cd_duplicata = DuplDescAcresc.dupl_cd_duplicata Where Duplicatas.dupl_nr_fatura = " & NFatura
        CarregaVetorDescAcresc Sql, Array("dupl_cd_duplicata", "deac_cd_descacresc", "dude_vl_descacresc"), Vetor4, 3
    End If
    '***************************************************************************************
    '*
    '*          NAO MUDE A POSICAO DO BLOCO ABAIXO ABAIXO
    '*          ESSE BLOCO DEVE SER A ULTIMA EXECUCAO DA SUB.
    '*          NADA MAIS DEVE SER EXECUTADO DEPOIS DO DESSE BLOCO
    '*          UNLOAD ME DENTRO DO CmdDesistir_Click
    '*
    '*
    '*          INICIO BLOCO
    '***************************************************************************************
    Exit Sub
    
TrataErro:
    funTrataErros (ComMensagem)
   ' Enumera a coleção de erros e apresenta
   ' as propriedades de cada erro ocorrido
   For Each errLoop In Conexao.Errors
      StrError = "Error #" & errLoop.Number & vbCr & _
         "   " & errLoop.Description & vbCr & _
         "   (Source: " & errLoop.Source & ")" & vbCr & _
         "   (SQL State: " & errLoop.SQLState & ")" & vbCr & _
         "   (NativeError: " & errLoop.NativeError & ")" & vbCr

   MsgBox StrError, vbCritical + vbOKOnly, "ATENÇÃO !!!"
   Next

   Resume Next
End Sub
Sub subEnviarEmail()
 'DANIEL COELHO - 16/05/2010

  'Exit Sub

  Dim XLT_ARQUIVO As String
  Dim XLO_RECORDSET As New ADODB.Recordset
  Dim XLT_MOTIVO As String
  Dim XLT_SERVIDOR As String
  Dim XLT_PORTA As String
  Dim XLO_PADRAO As New ADODB.Recordset
  Dim XLT_SQL As String
  Dim XLT_EMAIL As String
  Dim XLT_REMETENTE As String
  Dim XNumDoc As String
  Dim xOperador As Integer
  Dim XLT_MENSAGEM As String 'Mensagem que será enviada no email


  Me.MousePointer = vbHourglass

  'Pegando o Email do Remetente - Daniel Coelho 18/05/2011
  XLT_SQL = "SELECT  func_tx_Email FROM Funcionarios WHERE func_tx_Nome LIKE '" & XGT_USUARIO & "'"
  SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico

  If Not XLO_RECORDSET.EOF Then
    XLT_REMETENTE = XLO_RECORDSET!func_tx_Email
  Else
      MsgBox "Seu e-mail não está cadastrado. Favor cadastrar!", vbCritical, "ATENÇÃO"
      Me.MousePointer = vbDefault
      XLO_RECORDSET.Close
      Exit Sub
  End If
  XLO_RECORDSET.Close


  'Pega o número do Documento - Daniel Coelho 18/05/2011
  XLT_SQL = " SELECT nofi_nr_Documento FROM NotasFiscais WHERE nofi_cd_notafiscal= " & Chave
  SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico

  If Not XLO_RECORDSET.EOF Then
    XNumDoc = XLO_RECORDSET!nofi_nr_documento
    XLO_RECORDSET.Close

  End If


  XLT_MENSAGEM = "Emissão da Nota Fiscal nº " & XNumDoc & vbCrLf & _
                 "Cliente: " & CboFornecedor.Text & vbCrLf & _
                 "Emissão: " & DtpEmissao.Value & vbCrLf & _
                 "Valor: R$ " & Format$(TxtValor.Text, "##,##0.00") & vbCrLf & _
                 "Contrato: " & CboContrato.Text & vbCrLf
  If Not DatContrato.Recordset.EOF Then
    XLT_MENSAGEM = XLT_MENSAGEM & "Gestor: " & FunNulo(DatContrato.Recordset("func_tx_Nome").Value) & vbCrLf & vbCrLf
  Else
    XLT_MENSAGEM = XLT_MENSAGEM & "Gestor: " & vbCrLf & vbCrLf
  End If

  XLT_MENSAGEM = XLT_MENSAGEM & "*----------------------------*---------------------------------------*-------------------*-------------------*---------------------------------------*" & vbCrLf
  XLT_MENSAGEM = XLT_MENSAGEM & "|Centro de Resultado         |Conta Contábil                         |                 R$|                  %|Identificador                          |" & vbCrLf
  XLT_MENSAGEM = XLT_MENSAGEM & "*----------------------------*---------------------------------------*-------------------*-------------------*---------------------------------------*" & vbCrLf
  
    
  Dim Cr As String * 28
  Dim Conta As String * 39
  Dim valor As String * 19
  Dim percentual As String * 19
  Dim identificador As String * 39
  
  
    
    If (OptApropriacao.Value) Then
    
           Cr = Mid(DatPcr.Recordset("cere_cd_Estruturado").Value & " - " & DatPcr.Recordset("cere_tx_Descricao").Value, 1, 28)
           Conta = Mid(DatConta.Recordset("plco_cd_Estruturado").Value & " - " & DatConta.Recordset("plco_tx_DescContabil").Value, 1, 39)
           valor = Format$(Format$(TxtValor.Text, "##,##0.00"), "@@@@@@@@@@@@@@@@@@@")
           percentual = Format$(Format$(100, "##,##0.00"), "@@@@@@@@@@@@@@@@@@@")
           identificador = CboIdentificador2.Text
    
    
           XLT_MENSAGEM = XLT_MENSAGEM & "|" & Cr & "|" & Conta & "|" & valor & "|" & percentual & "|" & identificador & "|" & vbCrLf
           
    Else
       TDBGrid3.MoveFirst
       
       While Not TDBGrid3.EOF
       
           DatPcr.Refresh
           DatPcr.Recordset.Find ("cere_cd_pcr = " & TDBGrid3.Columns(0).Text)
       
           DatConta.Refresh
           DatConta.Recordset.Find ("plco_cd_codreduzido = " & TDBGrid3.Columns(3).Text)
           
           Cr = Mid(DatPcr.Recordset("cere_cd_Estruturado").Value & " - " & DatPcr.Recordset("cere_tx_Descricao").Value, 1, 28)
           Conta = Mid(DatConta.Recordset("plco_cd_Estruturado").Value & " - " & DatConta.Recordset("plco_tx_DescContabil").Value, 1, 39)
           
           valor = Format$(Format$(TDBGrid3.Columns(4).Text, "##,##0.00"), "@@@@@@@@@@@@@@@@@@@")
           percentual = Format$(TDBGrid3.Columns(7).Text, "@@@@@@@@@@@@@@@@@@@")
           
           DatIdentificador.Refresh
           DatIdentificador.Recordset.Find ("iden_cd_projeto = " & TDBGrid3.Columns(8).Text)

           identificador = DatIdentificador.Recordset("iden_tx_descricao").Value & " - " & Format$(DatIdentificador.Recordset("iden_vl_valor").Value, "##,##0.00")
    
           XLT_MENSAGEM = XLT_MENSAGEM & "|" & Cr & "|" & Conta & "|" & valor & "|" & percentual & "|" & identificador & "|" & vbCrLf
               
           TDBGrid3.MoveNext
       Wend
    
    End If
    
    XLT_MENSAGEM = XLT_MENSAGEM & "*----------------------------*---------------------------------------*-------------------*-------------------*---------------------------------------*"


  With FrmEnviarEmail
    .Servidor = XLT_SERVIDOR
    .Porta = XLT_PORTA
    .Assunto = "Emissão da Nota Fiscal nº: " & XNumDoc & " Cliente: " & CboFornecedor.Text
    .Mensagem = XLT_MENSAGEM
    .Remetente = XLT_REMETENTE

    .Show vbModal
 End With




  Me.MousePointer = vbDefault

End Sub

Sub subEnviarEmailRelatorio() '(XLT_STATUS As String)

  'Exit Sub
  
  Dim XLT_ARQUIVO As String
  Dim XLO_RECORDSET As New ADODB.Recordset
  Dim XLT_MOTIVO As String
  Dim XLT_SERVIDOR As String
  Dim XLT_PORTA As String
  Dim XLO_PADRAO As New ADODB.Recordset
  Dim XLT_SQL As String
  Dim XLT_EMAIL As String
  Dim XLT_REMETENTE As String
  Dim xOperador As Integer
  Dim XLT_MENSAGEM As String 'Mensagem que será enviada no email - Larissa Moura 19/05/08

  
  Me.MousePointer = vbHourglass
  
  XLT_SQL = "SELECT DISTINCT Diretor.func_tx_Email func_tx_EmailDiretor, Diretor.func_tx_Nome func_tx_NomeDiretor FROM CentroResultados " & _
          "INNER JOIN Funcionarios Diretor ON CentroResultados.func_cd_diretor = Diretor.func_cd_Operador "

  SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
  
  While Not XLO_RECORDSET.EOF
    XLT_EMAIL = XLT_EMAIL & XLO_RECORDSET.Fields("func_tx_EmailDiretor").Value & ";"
    XLO_RECORDSET.MoveNext
  Wend
  XLT_EMAIL = Left(XLT_EMAIL, Len(XLT_EMAIL) - 1)
  
  'Pegando o Email do Remetente
  XLT_SQL = "SELECT  func_tx_Email FROM Funcionarios WHERE func_tx_Nome LIKE '" & XGT_USUARIO & "'"
  SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico

  If Not XLO_RECORDSET.EOF Then
    XLT_REMETENTE = XLO_RECORDSET!func_tx_Email
  Else
      MsgBox "Seu e-mail não está cadastrado. Favor cadastrar!", vbCritical, "ATENÇÃO"
      Me.MousePointer = vbDefault
      XLO_RECORDSET.Close
      Exit Sub
  End If
  XLO_RECORDSET.Close
   
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  
  XGT_SQL = "EXEC sp_controlefaturamento @empresa = " & CStr(PCodEmpresa) & ", @mes = '" & Format("01/" & Format$(DtpEmissao.Value, "MM/YYYY"), "MM/DD/YYYY") & "'"
               
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XGT_SQL)
  
  XLT_ARQUIVO = App.Path & "\Relatorios\ControleFaturamento_" & Format(DtpEmissao.Value, "dd.MM.yyyy") & ".pdf"
  
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelControleFaturamento.rpt")
  
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
        
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroStatus").Text = Chr(34) & "Status: Compromissado e Realizado" & Chr(34)
    .GetItemByName("FiltroIdentificador").Text = Chr(34) + "Identificador: Geral" + Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & "Emissão: " & Format$(DtpEmissao.Value, "MM/yyyy") & Chr(34)
    .GetItemByName("FiltroCR").Text = Chr(34) + "Centro de Resultado: Geral" & Chr(34)
    .GetItemByName("FiltroFilial").Text = Chr(34) & "Filial: Geral" & Chr(34)
    .GetItemByName("data_email").Text = Chr(34) & Format$(DtpEmissao.Value, "dd/MM/yyyy") & Chr(34)
  End With
  
  SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSRELATORIO, "ADO"
  SubPreparaRelatorio XGR_RELATORIO, ""
  
  With XGR_RELATORIO
      .ExportOptions.FormatType = crEFTPortableDocFormat
      .ExportOptions.DestinationType = crEDTDiskFile
      .ExportOptions.DiskFileName = XLT_ARQUIVO
      .Export False
  End With
  
  Set XGR_RELATORIO = Nothing
  Set XGR_APLICACAO = Nothing
  
  XLT_MENSAGEM = "Segue Relatório Controle Faturamento do seguinte mês: " & Format(DtpEmissao.Value, "MM/yyyy") & ""

  With FrmEnviarEmail
    .Porta = XLT_PORTA
    .Servidor = XLT_SERVIDOR
    .Assunto = "RELATÓRIO CONTROLE FATURAMENTO " & Format$(DtpEmissao.Value, "dd/MM/yyyy")
    .Mensagem = XLT_MENSAGEM
    .Remetente = XLT_REMETENTE
    .Destinatario = XLT_EMAIL
    .Anexos = XLT_ARQUIVO
    .Show vbModal
  End With

  Set XLO_RECORDSET = Nothing
  DeleteFile (XLT_ARQUIVO)  'Deleta o arquivo criado
  Me.MousePointer = vbDefault

End Sub

Sub GravaVetorDuplDescAcresc()
    Dim ResFormulario As Object
    Dim x As Integer, y As Integer
    Dim AchouDupl As Boolean
         
    For x = 0 To Vetor2.UpperBound(1)
         If Vetor2(x, 13) <> Empty Then
             SubQOpenRecordset ResFormulario, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata = " & Vetor2(x, 13), Dinamico
             xNumFat = ResFormulario!dupl_nr_fatura
         Else
             SubQOpenRecordset ResFormulario, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata = -1", Dinamico
             ResFormulario.AddNew
         End If
    
         ResFormulario!dupl_nr_duplicata = Vetor2(x, 0)
         ResFormulario!dupl_dt_vencimento = Vetor2(x, 1)
         'ResFormulario!dupl_vl_valor = Vetor2(x, 2)
         ResFormulario!dupl_vl_GlosaDevolucao = Vetor2(x, 3)
         ResFormulario!dupl_vl_valor = Vetor2(x, 4)
         ResFormulario!dupl_tx_status = Vetor2(x, 5)
         ResFormulario!dupl_tx_TipoPagRec = Vetor2(x, 7)
         ResFormulario!dupl_tx_DocPagRec = Vetor2(x, 9)
         'If Vetor2(x, 8) = "  /  /  " Then
         If Not IsDate(Vetor2(x, 10)) Then
             ResFormulario!dupl_dt_pagrec = Null
         Else
             ResFormulario!dupl_dt_pagrec = Format$(Vetor2(x, 10), "DD/MM/YY")
         End If
         ResFormulario!coco_cd_codigo = Vetor2(x, 11)
         ResFormulario!dupl_nr_fatura = xNumFat
         ResFormulario!dupl_tx_debcred = Xdebcred
                     
         ResFormulario.Update
    Next
    ResFormulario.Close
    
    'Verificar se exite algum registro no vetor de Descontos/Acrescimos
    'sem um cod. correspondente no vetor de duplicata
    AchouDupl = False
    For y = 0 To Vetor4.UpperBound(1)
        x = 0
        While x <= Vetor2.UpperBound(1) And Not AchouDupl
            If Vetor4(y, 0) = Vetor2(x, 13) Then
                AchouDupl = True
            End If
            x = x + 1
        Wend
        If Not AchouDupl Then
            Conexao.Execute "DELETE from DuplDescAcresc WHERE dupl_cd_duplicata = " & Vetor4(y, 0)
            'Apaga a nota excluida na orelha de Comp.Dupl. da tabela de Duplicatas,
            'já que o vetor de dupl. não será apagado pois existe descontos/acrescimos relacionados a ele
            Conexao.Execute "DELETE from Duplicatas WHERE dupl_cd_duplicata = " & Vetor4(y, 0)
        End If
        
        AchouDupl = False
    Next
End Sub

Function ConsistenciaDatas() As Boolean
'Verifica se as datas seguem a ordem de preenchimento
'Se ConsistenciaDatas= TRUE    >> Datas consistentes
'Se ConsistenciaDatas= FALSE  >> Datas não consistentes
    ConsistenciaDatas = False
    If TabNotasFiscais.Tab = 0 Then
        'SE FOR BASE COMPETÊNCIA COMENTAR O IF ABAIXO
'            If DateDiff("d", MskEmissao.Text, MskEntrada.Text) < 0 Then
'                MsgBox "A data de emissão é posterior a data de entrada !", vbCritical, "ATENÇÃO"
'                MskEmissao.SetFocus
'                Exit Function
'            End If
    ElseIf TabNotasFiscais.Tab = 2 Then
       If DateDiff("d", DtpEmissao.Value, DtpVencDesconto.Value) < 0 Then
            MsgBox "A data de vencimento é anterior a data de emissão !", vbCritical, "ATENÇÃO"
            DtpVencDesconto.SetFocus
            Exit Function
       End If
    ElseIf TabNotasFiscais.Tab = 1 Then
       If Not IsNull(DtpVencimento.Value) Then
            If DateDiff("d", DtpEmissao.Value, DtpVencimento.Value) < 0 Then
                MsgBox "A data de vencimento é anterior a data de emissão !", vbCritical, "ATENÇÃO"
                If DtpVencimento.Enabled = True Then DtpVencimento.SetFocus
                Exit Function
            End If
       End If
       If CboStatus.ListIndex = 2 Then
       If Not IsNull(DtpPagamento.Value) Then
            If DateDiff("d", DtpEmissao.Value, DtpPagamento.Value) < 0 Then
                MsgBox "A data de pagamento é anterior a data de emissão !", vbCritical, "ATENÇÃO"
                DtpPagamento.SetFocus
                Exit Function
            End If
        End If
       End If
    End If
    ConsistenciaDatas = True
End Function

Private Sub CmdImportarXml_Click()
    panImportacao.Visible = True
End Sub

Private Sub CmdInsereDesconto_Click()
    If TabNotasFiscais.Tab = 2 Then
        FrmNotasFiscais.MousePointer = vbHourglass
        'If ExisteChave(1, Array("4"), Array(Fatura), Vetor1, TDBGrid1) Then Exit Sub
        ChaveD = -1
        XDesconto = "I"
        PrepararInsercao
        pandescontos.Visible = True
        pandescontos.Enabled = True
        
        CboDescontos.SetFocus
        DesabilitaBotoes
        FrmNotasFiscais.MousePointer = vbDefault
    End If
End Sub


Private Sub CmdInsereDistribuicao_Click()
    If TabNotasFiscais.Tab = 3 Then
        FrmNotasFiscais.MousePointer = vbHourglass
        XDistribuicao = "I"
        PrepararInsercao
        If LblValorNota.Caption = LblValorTotalDistrib Then
           MsgBox "As distribuições já atingiram o valor total da Nota Fiscal", vbCritical, "ATENÇÃO"
        Else
            PanDistribuicao.Visible = True
            PanDistribuicao.Enabled = True
            MskPcr2.SetFocus
            DesabilitaBotoes
        End If
        
        FrmNotasFiscais.MousePointer = vbDefault
    End If
End Sub

Private Sub CmdInsereduplicata_Click()
    If TabNotasFiscais.Tab = 1 Then
        FrmNotasFiscais.MousePointer = vbHourglass
        XDuplicata = "I"
        ChaveDp = -1
        If (LblValorLiquido1.Caption + CDbl(TxtDevolucao.Text)) = LblValorTotal.Caption Then
           MsgBox "As duplicatas já atingiram o valor total da Nota Fiscal", vbCritical, "ATENÇÃO"
        Else
            PnlCompDuplicata.Visible = True
            PnlCompDuplicata.Enabled = True
            TxtDocPagto2.Enabled = False
            DtpPagamento.Enabled = False
            
            PrepararInsercao
    
            'DesabilitaBotoes
            
            TxtValorDuplicata.SetFocus
        End If
        If CboStatus.Text = "Realizado" Then
            CboStatusduplicata.ListIndex = 1
            CboStatusduplicata.Enabled = False
        Else
            CboStatusduplicata.Enabled = True
        End If
    
        FrmNotasFiscais.MousePointer = vbDefault
    End If
End Sub

Private Sub CmdInsItem_Click()
    XLT_ITENS = "I"
    
    If Vetor5(0, 0) <> Empty Then
        If funSomaColuna(Vetor5, 4) = Format(TxtValor.Text, "standard") Then
            MsgBox "Os itens já atingiram o valor total da Nota Fiscal", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
    End If
    
    PanItens.Visible = True
    PanItens.Enabled = True
    TxtQtdItem.Text = ""
    TxtValorItem.Text = ""
    TxtDescricaoItem.Text = ""
    TxtQtdItem.SetFocus
    DesabilitaBotoes
End Sub

Private Sub CmdLimparHistorico_Click()
    CboHistorico.BoundText = 0
    CboHistorico.Text = ""
End Sub


Private Sub CmdLimparIdentif_Click()
    CboIdentificador2.BoundText = 0
    CboIdentificador2.Text = ""
End Sub

Private Sub cmdNovo_Click()
    Chave = -1
    XInserir = "I"
    XDistribuido = "N"
    NumDocAnt = ""
    chbExibirContratosInativos.Value = 0
    TabNotasFiscais.Tab = 0
    CmdVisualizarNF.Enabled = False
    CmdVisualizarBM.Enabled = False
    CmdVisualizarRM.Enabled = False
    CmdVisualizarCRISS.Enabled = False
    CmdVisualizarCRINSS.Enabled = False
        
    PrepararInsercao
    CboStatus.ListIndex = -1
    If EntrouDesc Then
       subLimpaVetor Vetor1, TDBGrid1
    End If
    If EntrouDupl Then
       subLimpaVetor Vetor2, TDBGrid2
    End If
    If EntrouDist Then
       subLimpaVetor Vetor3, TDBGrid3
    End If

    XFT_INSPARCMULTIPLA = "I"
    CboFornecedor.Enabled = False
    DtpEntrada.Enabled = False
    DtpEmissao.Enabled = False
    TxtValor.Enabled = False
    CboHistorico.Enabled = False
    CmdLimparHistorico.Enabled = False
    LblValorLiquido1.Enabled = False
    OptApropriacao.Value = True
    
    XLF_VALORTOTALDUPLICATA = 0
    XLF_VALORTOTALDISTRIBUICAO = 0

    EntrouDesc = False
    EntrouDupl = False
    EntrouDist = False

    CmdNovo.Enabled = False
    
    Vetor5.Clear
    Vetor5.ReDim 0, 0, 0, 0
    GrdItensNota.Refresh
    LblTotalItens.Caption = "0,00"
    
End Sub


Private Sub CmdProcurarBM_Click()
    
    On Error GoTo TrataErro
    
    DlgAbrirFigura.DialogTitle = "Procurar BM em PDF"
    DlgAbrirFigura.InitDir = Rep_Documents()
    DlgAbrirFigura.Filter = "Arquivo PDF(*.pdf)|*.pdf"
    'DlgAbrirFigura.FilterIndex = 1
    

    DlgAbrirFigura.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
    DlgAbrirFigura.CancelError = False
    DlgAbrirFigura.ShowOpen
    
    'Remover caminho do arquivo
    sFilenamewithpath = DlgAbrirFigura.FileName
    sFilename = Mid(sFilenamewithpath, InStrRev(sFilenamewithpath, "\") + 1, Len(sFilenamewithpath))
    TxtArquivoBM = sFilename
    
TrataErro:
    If Err Then
        MsgBox "Arquivo inválido !!", vbCritical, "ATENÇÃO"
    End If
End Sub

Private Sub CmdProcurarCRINSS_Click()

    On Error GoTo TrataErro

    DlgAbrirFigura.DialogTitle = "Procurar Comprovante de Retenções INSS em PDF"
    DlgAbrirFigura.InitDir = Rep_Documents()
    DlgAbrirFigura.Filter = "Arquivo PDF(*.pdf)|*.pdf"
    'DlgAbrirFigura.FilterIndex = 1
    
    DlgAbrirFigura.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
    DlgAbrirFigura.CancelError = False
    DlgAbrirFigura.ShowOpen
    
    'Remover caminho do arquivo
    sFilenamewithpath = DlgAbrirFigura.FileName
    sFilename = Mid(sFilenamewithpath, InStrRev(sFilenamewithpath, "\") + 1, Len(sFilenamewithpath))
    txtArquivoCRINSS = sFilename
             
TrataErro:
    If Err Then
        MsgBox "Arquivo inválido !!", vbCritical, "ATENÇÃO"
    End If
End Sub

Private Sub CmdProcurarCRISS_Click()

    On Error GoTo TrataErro

    DlgAbrirFigura.DialogTitle = "Procurar Comprovante de Retenções ISS em PDF"
    DlgAbrirFigura.InitDir = Rep_Documents()
    DlgAbrirFigura.Filter = "Arquivo PDF(*.pdf)|*.pdf"
    'DlgAbrirFigura.FilterIndex = 1

    DlgAbrirFigura.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
    DlgAbrirFigura.CancelError = False
    DlgAbrirFigura.ShowOpen
    
    'Remover caminho do arquivo
    sFilenamewithpath = DlgAbrirFigura.FileName
    sFilename = Mid(sFilenamewithpath, InStrRev(sFilenamewithpath, "\") + 1, Len(sFilenamewithpath))
    txtArquivoCRISS = sFilename
    
TrataErro:
    If Err Then
        MsgBox "Arquivo inválido !!", vbCritical, "ATENÇÃO"
    End If
End Sub

Private Sub CmdProcurarNF_Click()

    On Error GoTo TrataErro

    DlgAbrirFigura.DialogTitle = "Procurar Nota Fiscal em PDF"
    DlgAbrirFigura.InitDir = Rep_Documents()
    DlgAbrirFigura.Filter = "Arquivo PDF(*.pdf)|*.pdf"
    'DlgAbrirFigura.FilterIndex = 1

    DlgAbrirFigura.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
    DlgAbrirFigura.CancelError = False
    DlgAbrirFigura.ShowOpen
    
    'Remover caminho do arquivo
    sFilenamewithpath = DlgAbrirFigura.FileName
    sFilename = Mid(sFilenamewithpath, InStrRev(sFilenamewithpath, "\") + 1, Len(sFilenamewithpath))
    txtArquivoNF = sFilename
    
TrataErro:
    If Err Then
        MsgBox "Arquivo inválido !!", vbCritical, "ATENÇÃO"
    End If
End Sub

Private Sub CmdProcurarRM_Click()

    On Error GoTo TrataErro

    DlgAbrirFigura.DialogTitle = "Procurar RM em PDF"
    DlgAbrirFigura.InitDir = Rep_Documents()
    DlgAbrirFigura.Filter = "Arquivo PDF(*.pdf)|*.pdf"
    'DlgAbrirFigura.FilterIndex = 1

    DlgAbrirFigura.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
    DlgAbrirFigura.CancelError = False
    DlgAbrirFigura.ShowOpen
    
    'Remover caminho do arquivo
    sFilenamewithpath = DlgAbrirFigura.FileName
    sFilename = Mid(sFilenamewithpath, InStrRev(sFilenamewithpath, "\") + 1, Len(sFilenamewithpath))
    TxtArquivoRM = sFilename
    
TrataErro:
    If Err Then
        MsgBox "Arquivo inválido !!", vbCritical, "ATENÇÃO"
    End If

End Sub

Private Sub CmdRemoverDistribuicao_Click()
    Dim Houve_Erro As Integer

    If TabNotasFiscais.Tab = 3 Then
        Houve_Erro = False
        
        DesabilitaBotoes
       
        TDBGrid3.Enabled = False
       
        If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
            subRemoveRegistroVetor Vetor3, TDBGrid3
        End If
    
        If Vetor3(0, 0) <> Empty Then
            HabilitaBotoes
            LblValorTotalDistrib.Caption = funSomaColuna(Vetor3, 4)
            XLF_VALORTOTALDISTRIBUICAO = CDbl(LblValorTotalDistrib.Caption)
        Else
            LblValorTotalDistrib.Caption = ""
            XLF_VALORTOTALDISTRIBUICAO = 0
            CmdInsereDistribuicao.Enabled = True
        End If
       
        TDBGrid3.Enabled = True
     
        Exit Sub
    End If
    
RotuloErro:
    Houve_Erro = True
    funTrataErros (ComMensagem)
    Resume Next

End Sub

Private Sub CmdSairDesconto_Click()
    pandescontos.Visible = False
    pandescontos.Enabled = False
       
    XDesconto = ""
    TDBGrid1.Enabled = True
    
    If Vetor1(0, 0) <> Empty Then
       HabilitaBotoes
    Else
       DesabilitaBotoes
       CmdInsereDesconto.Enabled = True
    End If
End Sub

Private Sub CmdSairDistribuicao_Click()
    PanDistribuicao.Visible = False
    PanDistribuicao.Enabled = False
       
    XDistribuicao = ""
    TDBGrid3.Enabled = True
    
    If Vetor3(0, 0) <> Empty Then
       HabilitaBotoes
    Else
       CmdInsereDistribuicao.Enabled = True
    End If
End Sub

Private Sub CmdSairDuplicata_Click()
    
    PnlCompDuplicata.Visible = False
    PnlCompDuplicata.Enabled = False
    
    XDuplicata = ""
    TDBGrid2.Enabled = True
    
    TDBGrid2.MoveFirst
    If (TDBGrid2.ApproxCount) <> 0 Then
        CmdInsereduplicata.Enabled = True
        CmdAlteraduplicata.Enabled = True
        CmdExcluiduplicata.Enabled = True
        TDBGrid2.Bookmark = PosCursor
    Else
        CmdInsereduplicata.Enabled = True
    End If
        
End Sub



Private Sub CmdSairImportacao_Click()
    panImportacao.Visible = False
End Sub

Private Sub CmdSairItem_Click()
    PanItens.Visible = False
    PanItens.Enabled = False
       
    XLT_ITENS = ""
    GrdItensNota.Enabled = True
    
    If Vetor5(0, 0) <> Empty Then
       HabilitaBotoes
    Else
       CmdInsItem.Enabled = True
    End If
End Sub

Private Sub CmdVisualizarBM_Click()

    Dim XLO_RS As ADODB.Recordset
    Dim XLO_MSSTREAM As ADODB.Stream
    
    On Error GoTo TrataErro
    
    SubQOpenRecordset XLO_RS, "SELECT * FROM DocumentosNotasFiscais WHERE dono_tx_tipodocumento = 'B' AND nofi_cd_notafiscal = " & Chave, Estatico
    
        If Not XLO_RS.EOF Then
        
        DlgAbrirFigura.DialogTitle = "Salvar Comprovante de Retenções BM em PDF"
        DlgAbrirFigura.InitDir = Rep_Documents()
        DlgAbrirFigura.Filter = "Arquivo PDF(*.pdf)|*.pdf"
        'DlgAbrirFigura.FilterIndex = 1
        
        DlgAbrirFigura.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
        DlgAbrirFigura.CancelError = True
        DlgAbrirFigura.ShowSave
    
        If DlgAbrirFigura.FileName <> "" Then
        
            Set XLO_MSSTREAM = New ADODB.Stream
            XLO_MSSTREAM.Type = adTypeBinary
            XLO_MSSTREAM.Open
            XLO_MSSTREAM.Write XLO_RS.Fields("dono_im_documento").Value
            XLO_MSSTREAM.SaveToFile DlgAbrirFigura.FileName, adSaveCreateOverWrite

            If MsgBox("Arquivo salvo com sucesso em : " & DlgAbrirFigura.FileName & vbCrLf & "Abrir o arquivo?", vbYesNo + vbQuestion, "Pergunta") = vbYes Then
                AbreArquivo DlgAbrirFigura.FileName
            End If
        End If
    Else
        MsgBox "Não há arquivo de BM anexado a esse registro", vbInformation, "Informação"
    End If
    
    DlgAbrirFigura.FileName = ""
    
    Exit Sub
TrataErro:
    MsgBox "Erro. Entre em contato com suporte", vbCritical, "Erro"

End Sub

Private Sub CmdVisualizarCRINSS_Click()

    Dim XLO_RS As ADODB.Recordset
    Dim XLO_MSSTREAM As ADODB.Stream
    
    On Error GoTo TrataErro
    
    SubQOpenRecordset XLO_RS, "SELECT * FROM DocumentosNotasFiscais WHERE dono_tx_tipodocumento = 'I' AND nofi_cd_notafiscal = " & Chave, Estatico
       
    If Not XLO_RS.EOF Then
        
        DlgAbrirFigura.DialogTitle = "Salvar Comprovante de Retenções INSS em PDF"
        DlgAbrirFigura.InitDir = Rep_Documents()
        DlgAbrirFigura.Filter = "Arquivo PDF(*.pdf)|*.pdf"
        'DlgAbrirFigura.FilterIndex = 1
        
        DlgAbrirFigura.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
        DlgAbrirFigura.CancelError = True
        DlgAbrirFigura.ShowSave
    
        If DlgAbrirFigura.FileName <> "" Then
        
            Set XLO_MSSTREAM = New ADODB.Stream
            XLO_MSSTREAM.Type = adTypeBinary
            XLO_MSSTREAM.Open
            XLO_MSSTREAM.Write XLO_RS.Fields("dono_im_documento").Value
            XLO_MSSTREAM.SaveToFile DlgAbrirFigura.FileName, adSaveCreateOverWrite

            If MsgBox("Arquivo salvo com sucesso em : " & DlgAbrirFigura.FileName & vbCrLf & "Abrir o arquivo?", vbYesNo + vbQuestion, "Pergunta") = vbYes Then
                AbreArquivo DlgAbrirFigura.FileName
            End If
        End If
    Else
        MsgBox "Não há arquivo de Comprovante de Retenções INSS anexado a esse registro", vbInformation, "Informação"
        
    End If

    DlgAbrirFigura.FileName = ""
    
    Exit Sub
TrataErro:
    MsgBox "Erro. Entre em contato com suporte", vbCritical, "Erro"
End Sub

Private Sub CmdVisualizarCRISS_Click()

    Dim XLO_RS As ADODB.Recordset
    Dim XLO_MSSTREAM As ADODB.Stream
    
    On Error GoTo TrataErro
    
    SubQOpenRecordset XLO_RS, "SELECT * FROM DocumentosNotasFiscais WHERE dono_tx_tipodocumento = 'C' AND nofi_cd_notafiscal = " & Chave, Estatico
    
    If Not XLO_RS.EOF Then
        
        DlgAbrirFigura.DialogTitle = "Salvar Comprovante de Retenções ISS em PDF"
        DlgAbrirFigura.InitDir = Rep_Documents()
        DlgAbrirFigura.Filter = "Arquivo PDF(*.pdf)|*.pdf"
        'DlgAbrirFigura.FilterIndex = 1
        
        DlgAbrirFigura.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
        DlgAbrirFigura.CancelError = True
        DlgAbrirFigura.ShowSave
    
        If DlgAbrirFigura.FileName <> "" Then
        
            Set XLO_MSSTREAM = New ADODB.Stream
            XLO_MSSTREAM.Type = adTypeBinary
            XLO_MSSTREAM.Open
            XLO_MSSTREAM.Write XLO_RS.Fields("dono_im_documento").Value
            XLO_MSSTREAM.SaveToFile DlgAbrirFigura.FileName, adSaveCreateOverWrite

            If MsgBox("Arquivo salvo com sucesso em : " & DlgAbrirFigura.FileName & vbCrLf & "Abrir o arquivo?", vbYesNo + vbQuestion, "Pergunta") = vbYes Then
                AbreArquivo DlgAbrirFigura.FileName
            End If
        End If
    Else
        MsgBox "Não há arquivo de Comprovante de Retenções ISS anexado a esse registro", vbInformation, "Informação"
        
    End If
    
    DlgAbrirFigura.FileName = ""
    
    Exit Sub
TrataErro:
    MsgBox "Erro. Entre em contato com suporte", vbCritical, "Erro"
End Sub

Private Sub CmdVisualizarNF_Click()

    Dim XLO_RS As ADODB.Recordset
    Dim XLO_MSSTREAM As ADODB.Stream
    
    On Error GoTo TrataErro
    
    SubQOpenRecordset XLO_RS, "SELECT * FROM DocumentosNotasFiscais WHERE dono_tx_tipodocumento = 'N' AND nofi_cd_notafiscal = " & Chave, Estatico
    
    If Not XLO_RS.EOF Then
        
        DlgAbrirFigura.DialogTitle = "Salvar Nota Fiscal em PDF"
        DlgAbrirFigura.InitDir = Rep_Documents()
        DlgAbrirFigura.Filter = "Arquivo PDF(*.pdf)|*.pdf"
        'DlgAbrirFigura.FilterIndex = 1
        
        DlgAbrirFigura.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
        DlgAbrirFigura.CancelError = True
        DlgAbrirFigura.ShowSave
    
        If DlgAbrirFigura.FileName <> "" Then
        
            Set XLO_MSSTREAM = New ADODB.Stream
            XLO_MSSTREAM.Type = adTypeBinary
            XLO_MSSTREAM.Open
            XLO_MSSTREAM.Write XLO_RS.Fields("dono_im_documento").Value
            XLO_MSSTREAM.SaveToFile DlgAbrirFigura.FileName, adSaveCreateOverWrite

            If MsgBox("Arquivo salvo com sucesso em : " & DlgAbrirFigura.FileName & vbCrLf & "Abrir o arquivo?", vbYesNo + vbQuestion, "Pergunta") = vbYes Then
                AbreArquivo DlgAbrirFigura.FileName
            End If
        End If
    Else
        MsgBox "Não há arquivo de Nota Fiscal anexado a esse registro", vbInformation, "Informação"
        
    End If
    
    DlgAbrirFigura.FileName = ""
    
    Exit Sub
TrataErro:
    MsgBox "Erro. Entre em contato com suporte", vbCritical, "Erro"

End Sub


Private Sub CmdVisualizarRM_Click()

    Dim XLO_RS As ADODB.Recordset
    Dim XLO_MSSTREAM As ADODB.Stream
    
    On Error GoTo TrataErro
    
    SubQOpenRecordset XLO_RS, "SELECT * FROM DocumentosNotasFiscais WHERE dono_tx_tipodocumento = 'R' AND nofi_cd_notafiscal = " & Chave, Estatico
    
    If Not XLO_RS.EOF Then
        
        DlgAbrirFigura.DialogTitle = "Salvar RM em PDF"
        DlgAbrirFigura.InitDir = Rep_Documents()
        DlgAbrirFigura.Filter = "Arquivo PDF(*.pdf)|*.pdf"
        'DlgAbrirFigura.FilterIndex = 1
        
        DlgAbrirFigura.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
        DlgAbrirFigura.CancelError = True
        DlgAbrirFigura.ShowSave
    
        If DlgAbrirFigura.FileName <> "" Then
        
            Set XLO_MSSTREAM = New ADODB.Stream
            XLO_MSSTREAM.Type = adTypeBinary
            XLO_MSSTREAM.Open
            XLO_MSSTREAM.Write XLO_RS.Fields("dono_im_documento").Value
            XLO_MSSTREAM.SaveToFile DlgAbrirFigura.FileName, adSaveCreateOverWrite

            If MsgBox("Arquivo salvo com sucesso em : " & DlgAbrirFigura.FileName & vbCrLf & "Abrir o arquivo?", vbYesNo + vbQuestion, "Pergunta") = vbYes Then
                AbreArquivo DlgAbrirFigura.FileName
            End If
        End If
    Else
        MsgBox "Não há arquivo de RM anexado a esse registro", vbInformation, "Informação"
    End If
    
    DlgAbrirFigura.FileName = ""
    
    Exit Sub
TrataErro:
    MsgBox "Erro. Entre em contato com suporte", vbCritical, "Erro"

End Sub

Private Sub Form_Activate()
    Set Formulario = FrmNotasFiscais
End Sub

Private Sub Form_Load()
    Dim ResFat As Object
    Dim XLO_CHECAR As Object
    
    On Error GoTo TrataErro
    
    'PrimeiraVez = True
    ImportacaoXml = False
    
    subManutencaoJanelasAtivas "I", "FrmNotasFiscais"
    
    Set Formulario = FrmNotasFiscais
        
    If BarraFerramentasPressionada Then
        XInserir = "I"
    End If

    'CliqueBarraFerramentas = False
    
    'Obter o código do tipo de documento que tenha a sigla NFFS
    SubQOpenRecordset XLO_CHECAR, "SELECT tido_cd_TipoDoc FROM TipoDocumentos WHERE tido_tx_Sigla = 'NFFS'", Estatico
    XFL_TIPODOC = XLO_CHECAR!tido_cd_TipoDoc
    XLO_CHECAR.Close
    
    subConectarControleDadosNV DatIdentificador, "SELECT *, iden_tx_Descricao + ' - ' + REPLACE(CONVERT(varchar, iden_vl_valor), '.', ',') Descricao FROM Identificadores ORDER BY iden_tx_descricao", Estatico
    
    'Comum às orelhas de dados gerais e duplicatas
    'subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    If Mid(PEmpresa, 1, 10) = "QUALIDADOS" Or Mid(PEmpresa, 1, 8) = "QUALINFO" Then
        subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where coco_tx_CGCRaiz = '" & Mid(XGT_CGC, 1, 10) & "' ORDER BY coco_tx_Descricao", Estatico
    Else
        subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    End If
    
    'Comum às orelhas de dados gerais e distribuição
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico

    subConectarControleDadosNV DatHistorico, "SELECT * FROM Historicos WHERE hist_tx_Tipo = 'R' ORDER BY hist_tx_descricao", Estatico
    subConectarControleDadosNV DatFornecedor, "SELECT * FROM ConsGENFornCli WHERE focl_tx_classe = 'C' and empr_cd_empresa = " & PCodEmpresa & " ORDER BY focl_tx_razaosocial ", Estatico
    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' and (plco_tx_recdesp= 'R' or plco_tx_recdesp= 'G') ORDER BY plco_tx_desccontabil", Estatico
    
    
    CboTipoPagto2.RemoveItem (1)
    CboTipoPagto2.RemoveItem (1)
    CboTipoPagto2.RemoveItem (1)
    CboTipoPagto2.RemoveItem (1)
    
    TDBGrid2.Columns("Tipo Pag.").Caption = "Tipo Rec."
    TDBGrid2.Columns("Doc. Pag.").Caption = "Doc. Rec."
    TDBGrid2.Columns("Data Pag.").Caption = "Data Rec."
    TDBGrid1.Columns("Vencimento").Visible = False
    LblVlDesc.Left = LblVencimento3.Left
    TxtValorDesconto.Left = DtpVencDesconto.Left
    LblVencimento3.Visible = False
    DtpVencDesconto.Visible = False
     
    EntrouDesc = False
    EntrouDupl = False
    EntrouDist = False

    CmdVisualizarNF.Enabled = False
    CmdVisualizarBM.Enabled = False
    CmdVisualizarRM.Enabled = False
    CmdVisualizarCRISS.Enabled = False
    CmdVisualizarCRINSS.Enabled = False
        
    XFT_INSPARCMULTIPLA = "I"
    XTipoFatura = "Null"
    MskPcr.Mask = pPCRmascara
    MskPcr2.Mask = pPCRmascara
    NumDocAnt = ""

    XDistribuido = "N"
    
    subCarregaVetores
    
    If XInserir = "I" Then
        TxtDocSubstituido.Enabled = True
        LblValorTotal.Caption = ""
        LblValorTotalDistrib.Caption = ""
        PrepararInsercao
    ElseIf XInserir = "A" Then
'        subQOpenRecordset ResFat, "SELECT NotasFiscais.nofi_tx_tipofatura FROM NotasFiscais where NotasFiscais.nofi_nr_fatura =" & NFatura, "Estatico"
'        If Not IsNull(ResFat!nofi_tx_tipofatura) Then
'            XTipoFatura = ResFat!nofi_tx_tipofatura
'        End If
'        ResFat.Close
        PreencheCampos (XFormulario)
        If XFormulario = "TelaDuplicatas" Then 'Foi chamado da tela de Duplicata
            If Status <> "0" And Tipo = "0" Then 'Não é previsto e o tipo Doc. não gera dupl. automaticamente
                FrmNotasFiscais.TabNotasFiscais.Tab = 1
            End If
        End If
        If Status <> "2" Then
            HabilitaControles
        Else
            DesabilitaRealizado "Nota", False
        End If
        
        Dim XLO_RS As ADODB.Recordset
        SubQOpenRecordset XLO_RS, "SELECT * FROM DocumentosNotasFiscais WHERE dono_tx_tipodocumento = 'B' AND nofi_cd_notafiscal = " & Chave, Estatico
    
        If Not XLO_RS.EOF Then
            CmdVisualizarBM.Enabled = True
        Else
            CmdVisualizarBM.Enabled = False
        End If
        XLO_RS.Close
        
        SubQOpenRecordset XLO_RS, "SELECT * FROM DocumentosNotasFiscais WHERE dono_tx_tipodocumento = 'R' AND nofi_cd_notafiscal = " & Chave, Estatico
        If Not XLO_RS.EOF Then
            CmdVisualizarRM.Enabled = True
        Else
            CmdVisualizarRM.Enabled = False
        End If
        XLO_RS.Close
        
        SubQOpenRecordset XLO_RS, "SELECT * FROM DocumentosNotasFiscais WHERE dono_tx_tipodocumento = 'N' AND nofi_cd_notafiscal = " & Chave, Estatico
        If Not XLO_RS.EOF Then
            CmdVisualizarNF.Enabled = True
        Else
            CmdVisualizarNF.Enabled = False
        End If
        XLO_RS.Close
        
        SubQOpenRecordset XLO_RS, "SELECT * FROM DocumentosNotasFiscais WHERE dono_tx_tipodocumento = 'C' AND nofi_cd_notafiscal = " & Chave, Estatico
        If Not XLO_RS.EOF Then
            CmdVisualizarCRISS.Enabled = True
        Else
            CmdVisualizarCRISS.Enabled = False
        End If
        XLO_RS.Close
        
        SubQOpenRecordset XLO_RS, "SELECT * FROM DocumentosNotasFiscais WHERE dono_tx_tipodocumento = 'I' AND nofi_cd_notafiscal = " & Chave, Estatico
        If Not XLO_RS.EOF Then
            CmdVisualizarCRINSS.Enabled = True
        Else
            CmdVisualizarCRINSS.Enabled = False
        End If
        XLO_RS.Close
        
        Set XLO_RS = Nothing

        CmdImportarXml.Enabled = False
        
    End If
    
    
    
    
      '******************REGISTRA LOG DA OPERAÇÃO - PARTE 1**************************
    'Inicializa variáveis de log - Larissa 25/06/2008
    ReDim XFV_VETORLOG(50) As Variant 'linha de código alterada em 29/01/09 - Patrícia. Anterior:ReDim XFV_VETORLOG(31) As Variant
    XFT_CONTADORLOG = 0
    
    'NOTA FISCAL
    If XInserir = "I" Then ReDim XFM_MATRIZNOTAFISCAL(10, 2) As Variant
    If XInserir = "A" Then ReDim XFM_MATRIZNOTAFISCAL(10, 3) As Variant
        
    'Nome dos campos da nota fiscal
    XFM_MATRIZNOTAFISCAL(0, 0) = "Nº Doc"
    XFM_MATRIZNOTAFISCAL(1, 0) = "Num Fatura"
    XFM_MATRIZNOTAFISCAL(2, 0) = "Valor"
    XFM_MATRIZNOTAFISCAL(3, 0) = "Serie"
    XFM_MATRIZNOTAFISCAL(4, 0) = "Status"
    If EntSaida = "E" Then XFM_MATRIZNOTAFISCAL(5, 0) = "Cliente"
    If EntSaida = "S" Then XFM_MATRIZNOTAFISCAL(5, 0) = "Fornecedor"
    XFM_MATRIZNOTAFISCAL(6, 0) = "Tipo Doc."
    XFM_MATRIZNOTAFISCAL(7, 0) = "Data Competencia" 'Data de entrada da nota no sistema
    XFM_MATRIZNOTAFISCAL(8, 0) = "Data Emissão"  'Data de emissão da nota
    XFM_MATRIZNOTAFISCAL(9, 0) = "Historico"
    
    'Dados originais da nota
    XFM_MATRIZNOTAFISCAL(0, 1) = PanNumDoc.Caption
    XFM_MATRIZNOTAFISCAL(2, 1) = Format$(FunNuloVal(TxtValor.Text), "##,##0.00")
    XFM_MATRIZNOTAFISCAL(3, 1) = TxtSerie.Text
    XFM_MATRIZNOTAFISCAL(4, 1) = CboStatus.Text
    XFM_MATRIZNOTAFISCAL(5, 1) = CboFornecedor.Text
    XFM_MATRIZNOTAFISCAL(6, 1) = "NFFS"
    XFM_MATRIZNOTAFISCAL(7, 1) = Format$(DtpEntrada.Value, "DD/MM/YY")
    XFM_MATRIZNOTAFISCAL(8, 1) = Format$(DtpEmissao.Value, "DD/MM/YY")
    XFM_MATRIZNOTAFISCAL(9, 1) = FunNulo(CboHistorico.Text)
    
    
    'PAGAMENTO
    If XInserir = "I" Then ReDim XFM_MATRIZPAGAMENTO(10, 2) As Variant
    If XInserir = "A" Then ReDim XFM_MATRIZPAGAMENTO(10, 3) As Variant
    
    XFM_MATRIZPAGAMENTO(0, 0) = "Num Fatura" 'Número da fatura
    XFM_MATRIZPAGAMENTO(1, 0) = "Cod"
    XFM_MATRIZPAGAMENTO(2, 0) = "Valor"
    XFM_MATRIZPAGAMENTO(3, 0) = "Status"
    XFM_MATRIZPAGAMENTO(4, 0) = "Data Venc"
    XFM_MATRIZPAGAMENTO(5, 0) = "Tipo Pagto"
    XFM_MATRIZPAGAMENTO(6, 0) = "Conta Corrente"
    XFM_MATRIZPAGAMENTO(7, 0) = "Banco Cliente"
    XFM_MATRIZPAGAMENTO(8, 0) = "Doc Pagto"
    XFM_MATRIZPAGAMENTO(9, 0) = "Data Pagto"
    
    'Dados originais do pagamento
'    XFM_MATRIZPAGAMENTO(0, 1) = MskNumdocumento.Text
    XFM_MATRIZPAGAMENTO(1, 1) = "U"
    XFM_MATRIZPAGAMENTO(2, 1) = Format$(FunNuloVal(TxtValor.Text), "##,##0.00")
    XFM_MATRIZPAGAMENTO(3, 1) = CboStatus.Text
    XFM_MATRIZPAGAMENTO(4, 1) = ""
    XFM_MATRIZPAGAMENTO(5, 1) = ""
    XFM_MATRIZPAGAMENTO(6, 1) = ""
    XFM_MATRIZPAGAMENTO(7, 1) = ""
    XFM_MATRIZPAGAMENTO(8, 1) = ""
    XFM_MATRIZPAGAMENTO(9, 1) = ""
    
    'APROPRIAÇÃO
    If XInserir = "I" Then ReDim XFM_MATRIZAPROPRIACAO(6, 2) As Variant
    If XInserir = "A" Then ReDim XFM_MATRIZAPROPRIACAO(6, 3) As Variant
     
    XFM_MATRIZAPROPRIACAO(0, 0) = "Nota Fiscal"
    XFM_MATRIZAPROPRIACAO(1, 0) = "Centro Custo"
    XFM_MATRIZAPROPRIACAO(2, 0) = "Conta Contábil"
    XFM_MATRIZAPROPRIACAO(3, 0) = "Percentual"
    XFM_MATRIZAPROPRIACAO(4, 0) = "Valor"
    XFM_MATRIZAPROPRIACAO(5, 0) = "Identificador"
    
    'Dados originais da apropriação
    XFM_MATRIZAPROPRIACAO(0, 1) = PanNumDoc.Caption
    XFM_MATRIZAPROPRIACAO(1, 1) = CboPcr.Text
    XFM_MATRIZAPROPRIACAO(2, 1) = CboPlanoContas.Text
    XFM_MATRIZAPROPRIACAO(3, 1) = "100%"
    XFM_MATRIZAPROPRIACAO(4, 1) = Format$(FunNuloVal(TxtValor.Text), "##,##0.00")
    XFM_MATRIZAPROPRIACAO(5, 1) = CboIdentificador2.Text
    
    '*****************************FIM LOG - PARTE 1********************************
    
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
    End If
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "FrmNotasFiscais"
End Sub

Private Sub MskConta_GotFocus()
    Call subSelecionaMSK(Mskconta)
End Sub
Private Sub MskConta_LostFocus()
    If Mskconta.Text <> "" Then
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            Mskconta.Text = Format(Mskconta.Text, XGT_MSKCODREDUZIDO)
        End If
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
        If Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
            MskConta2.Text = Format(MskConta2.Text, XGT_MSKCODREDUZIDO)
        End If
        CboPlanoContas2.BoundText = MskConta2.Text
        If CboPlanoContas2.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskConta2.SetFocus
        End If
    End If
End Sub


Private Sub dtpEmissao_LostFocus()
    If Not ConsistenciaDatas Then Exit Sub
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
        If Len(MskPcr2.Text) <> Len(pPCRmascara) And pPCRnivel = 1 Then
            MskPcr2.Text = funFormataCCusto(MskPcr2.Text)
        End If
        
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

Private Sub dtpVencDesconto_LostFocus()
    If Not ConsistenciaDatas Then Exit Sub
End Sub

Private Sub dtpVencimento_LostFocus()
    If Not ConsistenciaDatas Then Exit Sub
End Sub

Private Sub CmdLimparIdentif2_Click()
    CboIdentificador.BoundText = 0
    CboIdentificador.Text = ""
End Sub

Private Sub OptApropriacao_Click()
    Mskconta.Text = ""
    CboPlanoContas.Text = ""
    CboPcr.Text = ""
    MskPcr.Enabled = True
    CboPcr.Enabled = True
    Mskconta.Enabled = True
    CboPlanoContas.Enabled = True
    TabApropriacao.TabEnabled(0) = True
    TabApropriacao.TabEnabled(1) = False
    TabApropriacao.Tab = 0
    
    XDistribuido = "N"
End Sub

Private Sub OptDistribuicao_Click()
    Dim XLT_SQL As String

    XLT_SQL = "SELECT * FROM ConsFINDistribNota WHERE nofi_cd_notafiscal = " & Chave & " and nofi_cd_notafiscal = " & Chave & ""
    subCarregaVetor XLT_SQL, Array("cere_cd_pcr", "cere_cd_estruturado", "plco_cd_conta", "plco_cd_codreduzido", "ValorDistrib", "dist_vl_GlosaDevolucao", "dist_vl_valor", "percentual", "iden_cd_Projeto", "iden_tx_Descricao"), Vetor3, TDBGrid3

    MskPcr.Mask = ""
    MskPcr.Text = ""
    MskPcr.Mask = pPCRmascara
    Mskconta.Text = ""
    CboPlanoContas.Text = ""
    CboPcr.Text = ""
    MskPcr.Enabled = False
    CboPcr.Enabled = False
    Mskconta.Enabled = False
    CboPlanoContas.Enabled = False
    TabApropriacao.TabEnabled(0) = False
    TabApropriacao.TabEnabled(1) = True
    TabApropriacao.Tab = 1

    XDistribuido = "S"
End Sub




Private Sub TabApropriacao_Click(PreviousTab As Integer)
    EntrouDist = True
    If Vetor3(0, 0) = Empty Then
        DesabilitaBotoes
        CmdInsereDistribuicao.Enabled = True
    End If
    LblValorNota.Caption = Format$(TxtValor.Text, "##,##0.00")
    LblValorTotalDistrib.Caption = funSomaColuna(Vetor3, 4)
    XLF_VALORTOTALDISTRIBUICAO = CDbl(LblValorTotalDistrib.Caption)
End Sub

Private Sub TabNotasFiscais_Click(PreviousTab As Integer)
    Dim Sql As String
    Dim ResNota As Object
    Dim ResForn As Object
    Dim XPrevRecolhimento As String
    Dim XVlDesconto As Double
    Dim XData As Date
    Dim Ano As Integer
    Dim Mes As Integer
    'Variáveis utilizada na alteração da duplicata a partir da Tela de Duplicatas
    Dim x As Integer
    
    If TabNotasFiscais.Tab <> 0 And XFormulario = "TelaNotasFiscais" Then
        If ChecarCamposOrelhaPrincipal Then
            TabNotasFiscais.Tab = 0
            Exit Sub
        End If
    End If
      
    '****Preenche o cabecalho das orelhas com o nome do Forn/cliente, nº doc/Serie****
    PnlDados1_1.Caption = (PanNumDoc.Caption & "/" & TxtSerie.Text)
    PnlDados2_2.Caption = (PanNumDoc.Caption & "/" & TxtSerie.Text)
    PnlDados3_3.Caption = (PanNumDoc.Caption & "/" & TxtSerie.Text)
    PnlDados1.Caption = (" CLIENTE: " & CboFornecedor.Text)
    PnlDados2.Caption = (" CLIENTE: " & CboFornecedor.Text)
    PnlDados3.Caption = (" CLIENTE: " & CboFornecedor.Text)
    '*********************************************************
      
    If TabNotasFiscais.Tab = 1 And Not EntrouDupl Then
        LblTipoPagamento.Caption = "Tipo Recebimento:"
        LblDocPagRec.Caption = "Doc. Recebimento:"
        LblPagamento.Caption = "Recebimento:"
        
'        Sql = "SELECT * FROM ConsFINCompDuplicata WHERE dupl_nr_fatura = " & NFatura
'        subCarregaVetor Sql, Array("dupl_nr_duplicata", "dupl_dt_vencimento", "ValorDuplicata", "dupl_vl_GlosaDevolucao", "Valor", "dupl_tx_status", "status", "dupl_tx_tipopagrec", "tipoPagto", "dupl_tx_docpagrec", "dupl_dt_pagrec", "coco_cd_codigo", "BAEmpresa", "bafo_cd_codigo", "BAFornecedor", "dupl_cd_duplicata"), Vetor2, TDBGrid2
    
        EntrouDupl = True
        If Vetor2(0, 0) = Empty Then
            DesabilitaBotoes
            CmdInsereduplicata.Enabled = True
        Else
            If XFormulario = "TelaDuplicatas" Then
                x = 0
                While x <= Vetor2.UpperBound(1) 'Utilizado para a alteração da duplicata, posicionando o cursor no registro desejado
                    If Vetor2(x, 13) = CStr(ChaveDp) Then
                        TDBGrid2.Bookmark = x
                        PosCursor = x
                        x = Vetor2.UpperBound(1)
                    End If
                    x = x + 1
                Wend
                CmdAlteraduplicata_Click
                TDBGrid2.Bookmark = PosCursor
            End If
        End If
        LblValorTotal = funSomaColuna(Vetor2, 2)
        XLF_VALORTOTALDUPLICATA = CDbl(LblValorTotal.Caption)
        If EntrouDesc Then
            If Vetor1(0, 0) <> Empty Then
                LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
            End If
        End If
    ElseIf TabNotasFiscais.Tab = 2 Then
        If ChecarCamposOrelhaSecundaria Then
            TabNotasFiscais.Tab = 3
            Exit Sub
        End If
        If Not EntrouDesc Then
            subConectarControleDadosNV DatDescontosNF, "SELECT * FROM ConsFINPlCDescImp WHERE desc_tx_classe = 'I' and desc_tx_fonte = 'S' and (empr_cd_empresa= " & PCodEmpresa & " or (empr_cd_empresa is null)) ORDER BY desc_tx_descricao", "Estatico"
                    
'            Sql = "SELECT DescontosNF.*,DescontosImpostos.desc_tx_descricao FROM DescontosNF LEFT JOIN DescontosImpostos ON DescontosNF.desc_cd_desconto = DescontosImpostos.desc_cd_desconto WHERE DescontosNF.deen_nr_fatura = " & NFatura
'            subCarregaVetor Sql, Array("desc_tx_descricao", "deen_dt_prevrecolhimento", "deen_vl_valor", "desc_cd_desconto", "deen_nr_fatura"), Vetor1, TDBGrid1
'            If Vetor1(0, 0) = Empty Then
'                DesabilitaBotoes
'                CmdInsereDesconto.Enabled = True
'            End If
'            If XInserir = "I" Then
'                'Verifica se o cliente possui um imposto cadastrado
'                SubQOpenRecordset ResForn, "SELECT DescontosImpostos.desc_cd_desconto, DescontosImpostos.desc_tx_descricao,DescontosImpostos.desc_tx_diarecolhimento,DescontosImpostos.desc_tx_tipobase, DescontosImpostos.desc_tx_fonte, DescontosImpostos.desc_vl_taxa FROM DescontosImpostos where descontosimpostos.desc_tx_fonte = 'S'", "Estatico"
'                XCopiar = ""
'                If Not (ResForn.BOF And ResForn.EOF) And ImportacaoXml = False Then
'                    ResForn.MoveFirst
'                    Do While Not ResForn.EOF
'                       XVlDesconto = Format$(((CDbl(TxtValor.Text) * (ResForn!desc_vl_taxa)) / 100), "##,##0.00")
'                       subInsereRegistroVetor Array(ResForn!desc_tx_descricao, "  /  /  ", XVlDesconto, ResForn!desc_cd_desconto, "", XVlDesconto / CDbl(TxtValor.Text)), Vetor1, TDBGrid1
'                       ResForn.MoveNext
'                       HabilitaBotoes
'                    Loop
'                    ResForn.Close
'                End If
'            End If
'            LblValorLiquido1.Caption = Format$((CDbl(TxtValor.Text) - funSomaColuna(Vetor1, 2) - CDbl(TxtDevolucao.Text)), "##,##0.00")
            EntrouDesc = True
        End If
   ElseIf TabNotasFiscais.Tab = 3 Then
        If ChecarCampoContrato Then
            TabNotasFiscais.Tab = 3
            Exit Sub
        End If
    End If
End Sub

Private Sub TxtDocPagto2_LostFocus()
    If CboTipoPagto2.ListIndex = 0 Then
        TxtDocPagto2.Text = Format(TxtDocPagto2, "0000000")
    End If
End Sub


Private Sub TxtDocSubstituido_LostFocus()
    TxtDocSubstituido = Format(TxtDocSubstituido, "0000000000")
End Sub


Private Sub TxtPercDistribuicao_GotFocus()
    Call subSelecionaTXT(TxtPercDistribuicao)
End Sub


Private Sub TxtPercDistribuicao_KeyPress(KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If

End Sub

Private Sub TxtPercDistribuicao_LostFocus()
    If TxtPercDistribuicao.Text <> "" Then
        TxtVldistribuicao.Text = Format$(((CDbl(TxtValor.Text) * CDbl(TxtPercDistribuicao.Text)) / 100), "##,##0.00")
    End If
End Sub

Private Sub txtValor_KeyPress(KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If

End Sub

Private Sub TxtValor_LostFocus()
    If IsNumeric(TxtValor.Text) Then
        TxtValor.Text = Format$(TxtValor.Text, "##,##0.00")
        LblValorLiquido1.Caption = Format$(TxtValor.Text - CDbl(TxtDevolucao.Text), "##,##0.00")
    Else
        TxtValor.Text = ""
    End If
End Sub

Private Sub TxtValorDesconto_KeyPress(KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If

End Sub


Private Sub TxtValorDuplicata_KeyPress(KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If

End Sub

Private Sub TxtValorDuplicata_LostFocus()
    If IsNumeric(TxtValorDuplicata.Text) Then
        TxtValorDuplicata.Text = Format$(TxtValorDuplicata.Text, "##,##0.00")
    Else
        TxtValorDuplicata.Text = ""
    End If
End Sub


Private Sub TxtValorItem_KeyPress(KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If
End Sub


Private Sub TxtValorItem_LostFocus()
    If IsNumeric(TxtValorItem.Text) Then
        TxtValorItem.Text = Format$(TxtValorItem.Text, "##,##0.00")
    Else
        TxtValorItem.Text = ""
    End If
End Sub


Private Sub TxtVldistribuicao_GotFocus()
    Call subSelecionaTXT(TxtVldistribuicao)

End Sub


Private Sub TxtVldistribuicao_KeyPress(KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
        KeyAscii = 0
    End If

End Sub

Private Sub TxtVldistribuicao_LostFocus()
    If TxtVldistribuicao.Text <> "" Then
    
        TxtPercDistribuicao.Text = ((CDbl(TxtVldistribuicao.Text) / CDbl(TxtValor.Text)) * 100)
    End If

End Sub

Public Sub SubAlterarDataSource_Subrelatorios(XLO_CRRELATORIO As CRAXDRT.Report, _
  XLO_RSRELATORIO As ADODB.Recordset, XLT_NOMECONS As String)
    
  Dim XLO_CRSECTIONS As CRAXDRT.Sections
  Dim XLO_CRSECTION As CRAXDRT.Section
  Dim XLO_CRRELOBJ As CRAXDRT.ReportObjects
  Dim XLO_CRSUBOBJ As CRAXDRT.SubreportObject
  Dim XLO_CRSUBREPORT As CRAXDRT.Report
  Dim x As Integer
  Dim y As Integer
  
  Set XLO_CRSECTIONS = XLO_CRRELATORIO.Sections
  For x = 1 To XLO_CRSECTIONS.Count
    Set XLO_CRSECTION = XLO_CRSECTIONS.item(x)
    Set XLO_CRRELOBJ = XLO_CRSECTION.ReportObjects
    For y = 1 To XLO_CRRELOBJ.Count
      If XLO_CRRELOBJ.item(y).Kind = crSubreportObject Then
        Set XLO_CRSUBOBJ = XLO_CRRELOBJ.item(y)
        Set XLO_CRSUBREPORT = XLO_CRSUBOBJ.OpenSubreport
        If UCase(Trim(XLO_CRSUBREPORT.Database.Tables(1).Name)) = UCase(Trim(XLT_NOMECONS)) Then
          XLO_CRSUBREPORT.Database.Tables.item(1).SetDataSource XLO_RSRELATORIO
          XLO_CRSUBREPORT.Database.Verify
        End If
      End If
    Next
  Next
End Sub



Private Sub SubPreparaRelatorio(XLO_CRRELATORIO As CRAXDRT.Report, XLT_SELECAO As String)
  Dim XLP_IMPRESSORA As Printer
  
  'Faz a seleção dos registros
  If XLT_SELECAO <> "" Then
    XLO_CRRELATORIO.RecordSelectionFormula = XLT_SELECAO
  End If
  
  'Configura a página de acordo com as configurações da impressora atual
  Set XLP_IMPRESSORA = Printer
  If XFormulario <> "RelDAM" Then
    If XLO_CRRELATORIO.PaperSize <> crPaperA4 Then
      If XLP_IMPRESSORA.PaperSize = vbPRPSA4 Then
        XLO_CRRELATORIO.PaperSize = crPaperA4
        'Corrigindo as margens para relatório feito em Carta
        'Paisagem
        If XLO_CRRELATORIO.PaperOrientation = crLandscape Then
          XLO_CRRELATORIO.LeftMargin = 1475
          XLO_CRRELATORIO.RightMargin = 1190
        'Retrato
        Else
          If XLO_CRRELATORIO.LeftMargin > 280 Then
            XLO_CRRELATORIO.LeftMargin = XLO_CRRELATORIO.LeftMargin - 280
          End If
          If (XLO_CRRELATORIO.RightMargin > 56) Then
            XLO_CRRELATORIO.RightMargin = XLO_CRRELATORIO.RightMargin - 56
          End If
        End If
      Else
        XLO_CRRELATORIO.PaperSize = crPaperLetter
      End If
    End If
  End If
  
  'Verifica as diferenças entre as tabelas do banco e do relatório e atualiza
  XLO_CRRELATORIO.Database.Verify
End Sub

 Function HTMLDecode(ByVal html As String) As String
    Dim i As Long
    
    HTMLDecode = html
    
    Do
        ' search the next ampersand, exit if no more
        i = InStr(i + 1, HTMLDecode, "&")
        If i = 0 Then Exit Do

        If StrComp(Mid$(HTMLDecode, i, 6), "&nbsp;", vbTextCompare) = 0 Then
           HTMLDecode = Left$(HTMLDecode, i - 1) & " " & Mid$(HTMLDecode, i + 6)
        ElseIf StrComp(Mid$(HTMLDecode, i, 6), "&quot;", vbTextCompare) = 0 Then
            HTMLDecode = Left$(HTMLDecode, i - 1) & """" & Mid$(HTMLDecode, _
                i + 6)
        ElseIf StrComp(Mid$(HTMLDecode, i, 5), "&amp;", vbTextCompare) = 0 Then
            HTMLDecode = Left$(HTMLDecode, i - 1) & "&" & Mid$(HTMLDecode, _
                i + 5)
        ElseIf StrComp(Mid$(HTMLDecode, i, 4), "&lt;", vbTextCompare) = 0 Then
            HTMLDecode = Left$(HTMLDecode, i - 1) & "<" & Mid$(HTMLDecode, _
                i + 4)
        ElseIf StrComp(Mid$(HTMLDecode, i, 4), "&gt;", vbTextCompare) = 0 Then
            HTMLDecode = Left$(HTMLDecode, i - 1) & ">" & Mid$(HTMLDecode, _
                i + 4)
        ElseIf StrComp(Mid$(HTMLDecode, i, 6), "&ordm;", vbTextCompare) = 0 Then
            HTMLDecode = Left$(HTMLDecode, i - 1) & "º" & Mid$(HTMLDecode, _
                i + 6)
        End If
    Loop
    
    HTMLDecode = Replace(HTMLDecode, "<br />", "")
    HTMLDecode = Replace(HTMLDecode, "</div>", "")
    p = InStr(p + 1, HTMLDecode, ">")
    HTMLDecode = Mid$(HTMLDecode, p + 1, Len(HTMLDecode))
    
    
End Function

