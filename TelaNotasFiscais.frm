VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form TelaNotasFiscais 
   Caption         =   "Manutenção e Consulta de Contas a Pagar"
   ClientHeight    =   4680
   ClientLeft      =   60
   ClientTop       =   1245
   ClientWidth     =   11460
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4680
   ScaleWidth      =   11460
   WindowState     =   2  'Maximized
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   360
      Top             =   960
      Visible         =   0   'False
      Width           =   2460
      _ExtentX        =   4339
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
   Begin Threed.SSPanel PanTipoCancelamento 
      Height          =   3315
      Left            =   4920
      TabIndex        =   34
      Top             =   600
      Visible         =   0   'False
      Width           =   4215
      _Version        =   65536
      _ExtentX        =   7435
      _ExtentY        =   5847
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
      Alignment       =   8
      Begin VB.CommandButton Command1 
         Caption         =   "&Retornar"
         Height          =   255
         Left            =   3270
         TabIndex        =   29
         Top             =   2985
         Width           =   825
      End
      Begin VB.CommandButton CmdConfirmar 
         Caption         =   "&Confirmar"
         Height          =   255
         Left            =   2400
         TabIndex        =   28
         Top             =   3000
         Width           =   825
      End
      Begin VB.Frame FraTipo 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Tipos de Cancelamentos:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2715
         Left            =   120
         TabIndex        =   35
         Top             =   240
         Width           =   3960
         Begin VB.Frame FrmMotivo 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Outros motivos"
            Enabled         =   0   'False
            Height          =   930
            Left            =   1080
            TabIndex        =   41
            Top             =   1245
            Width           =   2805
            Begin VB.TextBox TxtOutrosMotivos 
               Height          =   675
               Left            =   120
               MaxLength       =   100
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   42
               Top             =   195
               Width           =   2685
            End
         End
         Begin VB.OptionButton OptOutros 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Outros"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   255
            TabIndex        =   27
            Top             =   1260
            Width           =   975
         End
         Begin VB.OptionButton OptPrazoValidade 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Findo prazo de validade"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   255
            TabIndex        =   25
            Top             =   726
            Width           =   2100
         End
         Begin VB.OptionButton OptErro 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Erro preenchimento"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   255
            TabIndex        =   24
            Top             =   480
            Width           =   1785
         End
         Begin VB.OptionButton OptForaSequencia 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Fora da sequência numérica e cronológica"
            ForeColor       =   &H00800000&
            Height          =   270
            Left            =   255
            TabIndex        =   26
            Top             =   960
            Width           =   3315
         End
         Begin VB.OptionButton OptRasura 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Rasura"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   255
            TabIndex        =   23
            Top             =   270
            Value           =   -1  'True
            Width           =   975
         End
         Begin MSComCtl2.DTPicker dtpCancelamento 
            Height          =   315
            Left            =   1080
            TabIndex        =   57
            Top             =   2280
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   84934657
            CurrentDate     =   37459
         End
         Begin VB.Label LblCancelamento 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "Data:"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   120
            TabIndex        =   58
            Top             =   2325
            Width           =   750
         End
      End
   End
   Begin Threed.SSPanel PanExtravio 
      Height          =   2505
      Left            =   4560
      TabIndex        =   36
      Top             =   840
      Visible         =   0   'False
      Width           =   4185
      _Version        =   65536
      _ExtentX        =   7382
      _ExtentY        =   4419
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
      Begin VB.Frame FraTipoExtravio 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Tipos de Extravio:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2010
         Left            =   150
         TabIndex        =   37
         Top             =   120
         Width           =   3930
         Begin VB.Frame FraOutros 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Outros motivos"
            Enabled         =   0   'False
            Height          =   930
            Left            =   1080
            TabIndex        =   40
            Top             =   1020
            Width           =   2775
            Begin VB.TextBox TxtOutros 
               Height          =   675
               Left            =   60
               MaxLength       =   100
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   19
               Top             =   195
               Width           =   2655
            End
         End
         Begin VB.Frame FraOcorrencia 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Nº da Ocorrência:"
            Height          =   630
            Left            =   1800
            TabIndex        =   39
            Top             =   255
            Width           =   2055
            Begin VB.TextBox TxtOcorrencia 
               Height          =   285
               Left            =   135
               TabIndex        =   20
               Top             =   240
               Width           =   1815
            End
         End
         Begin VB.OptionButton OptRoubo 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Roubo"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   180
            TabIndex        =   15
            Top             =   345
            Value           =   -1  'True
            Width           =   975
         End
         Begin VB.OptionButton OptPerda 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Perda"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   180
            TabIndex        =   16
            Top             =   585
            Width           =   1425
         End
         Begin VB.OptionButton OptAcidentes 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Acidentes"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   180
            TabIndex        =   17
            Top             =   825
            Width           =   1335
         End
         Begin VB.OptionButton OptOutros2 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Outros"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   180
            TabIndex        =   18
            Top             =   1065
            Width           =   975
         End
         Begin VB.Label LblOcorrencia 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Nº da Ocorrência:"
            Height          =   195
            Left            =   1425
            TabIndex        =   38
            Top             =   1080
            Width           =   1335
         End
      End
      Begin VB.CommandButton Command3 
         Caption         =   "&Confirmar"
         Height          =   255
         Left            =   2445
         TabIndex        =   21
         Top             =   2160
         Width           =   795
      End
      Begin VB.CommandButton Command2 
         Caption         =   "&Retornar"
         Height          =   255
         Left            =   3285
         TabIndex        =   22
         Top             =   2160
         Width           =   795
      End
   End
   Begin Threed.SSPanel panGeral 
      Align           =   2  'Align Bottom
      Height          =   1320
      Left            =   0
      TabIndex        =   30
      Top             =   3360
      Width           =   11460
      _Version        =   65536
      _ExtentX        =   20214
      _ExtentY        =   2328
      _StockProps     =   15
      Caption         =   "SSPanel1"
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
      Begin Threed.SSPanel PanBotoes 
         Height          =   825
         Left            =   0
         TabIndex        =   31
         Top             =   480
         Width           =   11010
         _Version        =   65536
         _ExtentX        =   19420
         _ExtentY        =   1455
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
         Begin VB.CommandButton CmdTransBancaria 
            Caption         =   "&Transf. Bancária"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   9120
            TabIndex        =   59
            Top             =   445
            Width           =   1800
         End
         Begin VB.CommandButton cmd_ImprimeNFS 
            Caption         =   "Imprimir &NF"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   5160
            TabIndex        =   51
            Top             =   0
            Width           =   1200
         End
         Begin VB.CommandButton cmdExtraviada 
            Caption         =   "Extraviada"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   0
            TabIndex        =   8
            Top             =   445
            Width           =   1195
         End
         Begin VB.CommandButton cmdBoleto 
            Caption         =   "&Boleto"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   6475
            TabIndex        =   6
            Top             =   0
            Width           =   1195
         End
         Begin VB.CommandButton CmdCancelar 
            Caption         =   "&Cancelar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   7800
            TabIndex        =   7
            Top             =   0
            Width           =   1195
         End
         Begin VB.CommandButton CmdAlterar 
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
            Height          =   345
            Left            =   1295
            TabIndex        =   3
            Top             =   0
            Width           =   1195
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
            Height          =   345
            Left            =   2595
            TabIndex        =   4
            Top             =   0
            Width           =   1195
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
            Height          =   345
            Left            =   1295
            TabIndex        =   9
            Top             =   445
            Width           =   1195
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
            Height          =   345
            Left            =   2590
            TabIndex        =   10
            Top             =   445
            Width           =   1195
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
            Height          =   345
            Left            =   7800
            TabIndex        =   14
            Top             =   445
            Width           =   1195
         End
         Begin VB.CommandButton CmdCopiar 
            Caption         =   "Copiar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   3885
            TabIndex        =   5
            Top             =   0
            Width           =   1195
         End
         Begin VB.CommandButton CmdRecibo 
            Caption         =   "&Recibo"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   5180
            TabIndex        =   12
            Top             =   445
            Width           =   1195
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
            Height          =   345
            Left            =   3885
            TabIndex        =   11
            Top             =   445
            Width           =   1195
         End
         Begin VB.CommandButton CmdDevGlosa 
            Caption         =   "De&volução"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   6475
            TabIndex        =   13
            Top             =   445
            Width           =   1195
         End
         Begin VB.CommandButton CmdInserir 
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
            Height          =   345
            Left            =   0
            TabIndex        =   2
            Top             =   0
            Width           =   1195
         End
      End
      Begin Threed.SSPanel panLocalizar 
         Height          =   375
         Left            =   0
         TabIndex        =   32
         Top             =   60
         Width           =   7635
         _Version        =   65536
         _ExtentX        =   13467
         _ExtentY        =   661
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
         Begin MSDataListLib.DataCombo cboLocalizar 
            Bindings        =   "TelaNotasFiscais.frx":0000
            Height          =   315
            Left            =   2430
            TabIndex        =   1
            Top             =   0
            Width           =   5160
            _ExtentX        =   9102
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "nofi_dt_entrada"
            BoundColumn     =   "nofi_cd_notafiscal"
            Text            =   ""
         End
         Begin VB.Label lblLocalizar 
            Alignment       =   1  'Right Justify
            Caption         =   "Localizar Competência:"
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   0
            TabIndex        =   33
            Top             =   45
            Width           =   2400
         End
      End
   End
   Begin Threed.SSPanel PanModeloNF 
      Height          =   1995
      Left            =   240
      TabIndex        =   52
      Top             =   1080
      Visible         =   0   'False
      Width           =   4215
      _Version        =   65536
      _ExtentX        =   7435
      _ExtentY        =   3519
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
      Alignment       =   6
      Begin VB.Frame FraModeloNF 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Modelo da Nota Fiscal:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1515
         Left            =   120
         TabIndex        =   55
         Top             =   120
         Width           =   3960
         Begin VB.ComboBox CboModelosNF 
            Height          =   315
            ItemData        =   "TelaNotasFiscais.frx":0015
            Left            =   360
            List            =   "TelaNotasFiscais.frx":0017
            TabIndex        =   56
            Text            =   "Selecione"
            Top             =   600
            Width           =   3255
         End
      End
      Begin VB.CommandButton Command6 
         Caption         =   "&Confirmar"
         Height          =   255
         Left            =   2280
         TabIndex        =   54
         Top             =   1680
         Width           =   825
      End
      Begin VB.CommandButton Command5 
         Caption         =   "&Retornar"
         Height          =   255
         Left            =   3240
         TabIndex        =   53
         Top             =   1680
         Width           =   825
      End
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Align           =   1  'Align Top
      Bindings        =   "TelaNotasFiscais.frx":0019
      Height          =   3330
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11460
      _ExtentX        =   20214
      _ExtentY        =   5874
      _LayoutType     =   4
      _RowHeight      =   30
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Competência"
      Columns(0).DataField=   "nofi_dt_entrada"
      Columns(0).NumberFormat=   "dd/mm/yy"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Status"
      Columns(1).DataField=   "nofi_tx_status"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Cliente"
      Columns(2).DataField=   "focl_tx_fantasia"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Nº Doc"
      Columns(3).DataField=   "nofi_nr_documento"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Série"
      Columns(4).DataField=   "nofi_tx_serie"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Valor"
      Columns(5).DataField=   "nofi_vl_valor"
      Columns(5).NumberFormat=   "Standard"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Emissão"
      Columns(6).DataField=   "nofi_dt_emissao"
      Columns(6).NumberFormat=   "dd/mm/yy"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Nº Proc. Rec."
      Columns(7).DataField=   "nofi_nr_fatura"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Histórico"
      Columns(8).DataField=   "nofi_tx_historico"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Exportado"
      Columns(9).DataField=   "nofi_tx_contabil"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Codigo"
      Columns(10).DataField=   "nofi_cd_notafiscal"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Controle"
      Columns(11).DataField=   "nofi_tx_controle"
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Contrato"
      Columns(12).DataField=   "Contrato"
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Nº Doc Subs. / Nº Novo Doc"
      Columns(13).DataField=   "nofi_nr_DocSubstituido"
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   14
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=14"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2090"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2011"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=17"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=128"
      Splits(0)._ColumnProps(10)=   "Column(1).Width=2170"
      Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=2090"
      Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=528"
      Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(16)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(18)=   "Column(1)._MinWidth=103613908"
      Splits(0)._ColumnProps(19)=   "Column(2).Width=4471"
      Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=4392"
      Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=528"
      Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(25)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(26)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(27)=   "Column(3).Width=1931"
      Splits(0)._ColumnProps(28)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(29)=   "Column(3)._WidthInPix=1852"
      Splits(0)._ColumnProps(30)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(31)=   "Column(3)._ColStyle=528"
      Splits(0)._ColumnProps(32)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(33)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(34)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(35)=   "Column(3)._MinWidth=104734912"
      Splits(0)._ColumnProps(36)=   "Column(4).Width=979"
      Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=900"
      Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=17"
      Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(42)=   "Column(4).AllowFocus=0"
      Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(44)=   "Column(5).Width=2090"
      Splits(0)._ColumnProps(45)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(5)._WidthInPix=2011"
      Splits(0)._ColumnProps(47)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(5)._ColStyle=786"
      Splits(0)._ColumnProps(49)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(50)=   "Column(5).AllowFocus=0"
      Splits(0)._ColumnProps(51)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(52)=   "Column(6).Width=1508"
      Splits(0)._ColumnProps(53)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(54)=   "Column(6)._WidthInPix=1429"
      Splits(0)._ColumnProps(55)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(56)=   "Column(6)._ColStyle=529"
      Splits(0)._ColumnProps(57)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(58)=   "Column(6).AllowFocus=0"
      Splits(0)._ColumnProps(59)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(60)=   "Column(7).Width=1561"
      Splits(0)._ColumnProps(61)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(62)=   "Column(7)._WidthInPix=1482"
      Splits(0)._ColumnProps(63)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(64)=   "Column(7)._ColStyle=17"
      Splits(0)._ColumnProps(65)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(66)=   "Column(7).AllowFocus=0"
      Splits(0)._ColumnProps(67)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(68)=   "Column(8).Width=9022"
      Splits(0)._ColumnProps(69)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(70)=   "Column(8)._WidthInPix=8943"
      Splits(0)._ColumnProps(71)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(72)=   "Column(8)._ColStyle=528"
      Splits(0)._ColumnProps(73)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(74)=   "Column(8).AllowFocus=0"
      Splits(0)._ColumnProps(75)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(76)=   "Column(9).Width=2725"
      Splits(0)._ColumnProps(77)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(78)=   "Column(9)._WidthInPix=2646"
      Splits(0)._ColumnProps(79)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(80)=   "Column(9)._ColStyle=528"
      Splits(0)._ColumnProps(81)=   "Column(9).Visible=0"
      Splits(0)._ColumnProps(82)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(83)=   "Column(9).AllowFocus=0"
      Splits(0)._ColumnProps(84)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(85)=   "Column(10).Width=2725"
      Splits(0)._ColumnProps(86)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(87)=   "Column(10)._WidthInPix=2646"
      Splits(0)._ColumnProps(88)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(89)=   "Column(10)._ColStyle=528"
      Splits(0)._ColumnProps(90)=   "Column(10).Visible=0"
      Splits(0)._ColumnProps(91)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(92)=   "Column(10).AllowFocus=0"
      Splits(0)._ColumnProps(93)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(94)=   "Column(11).Width=2725"
      Splits(0)._ColumnProps(95)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(96)=   "Column(11)._WidthInPix=2646"
      Splits(0)._ColumnProps(97)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(98)=   "Column(11)._ColStyle=528"
      Splits(0)._ColumnProps(99)=   "Column(11).Visible=0"
      Splits(0)._ColumnProps(100)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(101)=   "Column(11).AllowFocus=0"
      Splits(0)._ColumnProps(102)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(103)=   "Column(12).Width=2725"
      Splits(0)._ColumnProps(104)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(105)=   "Column(12)._WidthInPix=2646"
      Splits(0)._ColumnProps(106)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(107)=   "Column(12)._ColStyle=20"
      Splits(0)._ColumnProps(108)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(109)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(110)=   "Column(12)._MinWidth=166"
      Splits(0)._ColumnProps(111)=   "Column(13).Width=1402"
      Splits(0)._ColumnProps(112)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(113)=   "Column(13)._WidthInPix=1323"
      Splits(0)._ColumnProps(114)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(115)=   "Column(13)._ColStyle=20"
      Splits(0)._ColumnProps(116)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(117)=   "Column(13).Order=14"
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
      MultiSelect     =   2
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=2"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=32,.parent=13,.alignment=0"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=50,.parent=13,.alignment=0"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=47,.parent=14,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=48,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=49,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=58,.parent=13,.alignment=0"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=55,.parent=14,.alignment=2"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=56,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=57,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=90,.parent=13,.alignment=2"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=87,.parent=14"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=88,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=89,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=62,.parent=13,.alignment=1"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=59,.parent=14,.alignment=1"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=60,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=61,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=66,.parent=13,.alignment=2"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=63,.parent=14,.alignment=2"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=64,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=65,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=46,.parent=13,.alignment=2"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=43,.parent=14"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=44,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=45,.parent=17"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=70,.parent=13,.alignment=0"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=67,.parent=14,.alignment=2"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=68,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=69,.parent=17"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=82,.parent=13,.alignment=0"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=79,.parent=14,.alignment=2"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=80,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=81,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=74,.parent=13,.alignment=0"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=71,.parent=14,.alignment=2"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=72,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=73,.parent=17"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=78,.parent=13,.alignment=0"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=75,.parent=14,.alignment=2"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=76,.parent=15"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=77,.parent=17"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=54,.parent=13"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=51,.parent=14"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=52,.parent=15"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=53,.parent=17"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=86,.parent=13"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=83,.parent=14"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=84,.parent=15"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=85,.parent=17"
      _StyleDefs(92)  =   "Named:id=33:Normal"
      _StyleDefs(93)  =   ":id=33,.parent=0"
      _StyleDefs(94)  =   "Named:id=34:Heading"
      _StyleDefs(95)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(96)  =   ":id=34,.wraptext=-1"
      _StyleDefs(97)  =   "Named:id=35:Footing"
      _StyleDefs(98)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(99)  =   "Named:id=36:Selected"
      _StyleDefs(100) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(101) =   "Named:id=37:Caption"
      _StyleDefs(102) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(103) =   "Named:id=38:HighlightRow"
      _StyleDefs(104) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(105) =   "Named:id=39:EvenRow"
      _StyleDefs(106) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(107) =   "Named:id=40:OddRow"
      _StyleDefs(108) =   ":id=40,.parent=33"
      _StyleDefs(109) =   "Named:id=41:RecordSelector"
      _StyleDefs(110) =   ":id=41,.parent=34"
      _StyleDefs(111) =   "Named:id=42:FilterBar"
      _StyleDefs(112) =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanTipoFolha 
      Height          =   3015
      Left            =   4440
      TabIndex        =   43
      Top             =   600
      Visible         =   0   'False
      Width           =   3615
      _Version        =   65536
      _ExtentX        =   6376
      _ExtentY        =   5318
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
      Begin VB.CommandButton bntRetornarTPFolha 
         Caption         =   "Retornar"
         Height          =   255
         Left            =   2520
         TabIndex        =   48
         Top             =   2640
         Width           =   855
      End
      Begin VB.CommandButton btnConfirmarTpFolha 
         Caption         =   "Confirmar"
         Height          =   255
         Left            =   1560
         TabIndex        =   47
         Top             =   2640
         Width           =   855
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Tipo do Formulário"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2295
         Left            =   240
         TabIndex        =   44
         Top             =   240
         Width           =   3135
         Begin VB.OptionButton OptSalvador 
            BackColor       =   &H00E0E0E0&
            Height          =   195
            Left            =   2160
            TabIndex        =   46
            Top             =   1680
            Width           =   615
         End
         Begin VB.OptionButton optPraiadoForte 
            BackColor       =   &H00E0E0E0&
            Height          =   255
            Left            =   840
            TabIndex        =   45
            Top             =   1680
            Value           =   -1  'True
            Width           =   255
         End
         Begin VB.Label Label2 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Salvador"
            Height          =   255
            Left            =   1920
            TabIndex        =   50
            Top             =   1200
            Width           =   975
         End
         Begin VB.Label Label1 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Praia do Forte"
            Height          =   255
            Left            =   480
            TabIndex        =   49
            Top             =   1200
            Width           =   1215
         End
      End
   End
End
Attribute VB_Name = "TelaNotasFiscais"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Variáveis para viabilizar utilização dos grids unbound
Dim Vetor1 As New XArray
Dim xNumRecibo As String

'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PrimeiraVez As Boolean

Dim FRM_ContFil As Integer ' Contador que armazena o número de filtros ativos
Dim FRM_Ordem As String ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_Campos_Obrig As String ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TipoVar As String ' Tipo do campo a ser filtrado
Dim FRM_FiltroOrig As String ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FiltroAtual As String ' Indica o filtro atual da tabela corrente
Dim FRM_filtra_especial As Integer ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_Tem_Filtro As Boolean ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_ConTelaOrdem As Integer ' Indica o número de chaves utilizados para ordenação
Dim FRM_Quantid As Long  ' Quantidade de registros da tabela
Dim FRM_Filtrou As Boolean ' Informa se Algum campo foi filtrado
Dim FRM_Ordens() As Integer    ' Vetor que mantem a ordem dos campos
Dim FRM_Filtros() As String ' Array para armazenar os Filtros da Tabela

Dim FRM_BarraFerramentasPressionada As Boolean
Dim FRM_VariasVezes As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XInserir As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XOrigem As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLAtivo As String        'Atualizar o SQL Ativo após modificações de filtro e ordem
Dim XLT_TipoPapel                'Armazena o tipo do papel a ser impresso o relatório NF1

Dim XFV_VETORLOG() As Variant
Dim XFT_LOG As String
Dim XFT_CONTADORLOG As Integer
Dim XFM_MATRIZNOTAFISCAL As Variant
Dim XNumDocNovo As String           'Nº da nova nota


Sub subGeraNotaSubstituta()
    Dim XNumDoc As String           'Nº da Nota que está sendo gerada
    Dim ResFormulario As Object     'Abre a tabela de Notas para cadastar a nova
    Dim ChaveTemp As Variant
    Dim XLT_INSERIRTEMP As String
    Dim XLO_CHECAR As Object        'Buscar campos de outras tabelas
    Dim XLO_NFANTIGA As Object      'Abre a tabela de notas com a nota que está sendo copiada
    Dim XLO_DESCACRESCDUPLANTIGA As Object  'Abre a tabela com DescAcresc que estam sendo copiada
    Dim XLO_NFATUAL As Object       'Utilizado para acessar as tabelas Abre a tabela de notas com a nota que está sendo copiada
    Dim XLL_CODDUPL As Long         'Código da Duplicata
    Dim XLL_FATURA As Long          'Número da fatura
    
'    '***************CONTABILIDADE*******************
'    'Comp ou Realizado, possui o módulo de contabilidade, exporta base provisão, e se pela data é preciso provisionar
'    If CboStatus.Text <> "Previsto" And XGT_TIPOEXPORTACAO = "PC" And XFB_PROVISIONA Then
'        'A variável XLB_PROVISIONA foi incluida p/ verificar se (DtPagRec-DtEntrada) >= XGI_QTDDIASPROVISAO
'        If XFB_PROVISIONA Then
'            If funMesFechado(DtpEntrada.Value) <> "A" Then
'                MsgBox "Não é possível cadastrar/alterar a Nota nessa data, pois o mês contábil já foi fechado. " _
'                    + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
'                Exit Sub
'            Else
'                DatFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
'                While IsNull(DatFornecedor.Recordset.Fields("plco_cd_ContaCusto")) Or DatFornecedor.Recordset.Fields("plco_cd_ContaCusto") = ""
'                    ChaveTemp = Chave
'                    If MsgBox("O Cliente não possui Conta Contábil para provisão." _
'                        + Chr(13) + "Clique em 'Sim' para cadastrá-la ou 'Não' para sair do cadastro da nota.", vbQuestion + vbYesNo, "ATENÇÃO") = vbNo Then
'                        Exit Sub
'                    End If
'                    Pessoa = DatFornecedor.Recordset.Fields("focl_tx_Tipo")
'                    FornClie = DatFornecedor.Recordset.Fields("focl_tx_classe")
'
'                    XFormForn = "FrmNotasFiscais"
'                    XLT_INSERIRTEMP = XInserir
'                    XInserir = "A"
'                    Chave = DatFornecedor.Recordset.Fields("focl_cd_forncli")
'                    FrmFornecedores.TxtCgc = DatFornecedor.Recordset.Fields("focl_tx_cgccpf")
'                    FrmFornecedores.Show 1
'                    Chave = ChaveTemp
'                    XInserir = XLT_INSERIRTEMP
'                    Set Formulario = FrmNotasFiscais
'                    FrmNotasFiscais.DatFornecedor.Refresh
'                    FrmNotasFiscais.CboFornecedor.BoundText = XGV_FornNotaFiscal
'                    DatFornecedor.Recordset.Bookmark = CboFornecedor.SelectedItem
'                Wend
'            End If
'        End If
'    End If

    'Abre o banco de Dados
    SubQOpenRecordset ResFormulario, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
    ResFormulario.AddNew
    
    '******Gera Novo nº documento********
    SubQOpenRecordset XLO_CHECAR, "SELECT * FROM Empresas WHERE empr_cd_Empresa = " & PCodEmpresa, Dinamico
        
    XNumDoc = XLO_CHECAR!empr_nr_DocQualifats + 1
    XLO_CHECAR!empr_nr_DocQualifats = (XLO_CHECAR!empr_nr_DocQualifats + 1)
      
    XLO_CHECAR.Update
    XLO_CHECAR.Close
    '************************************
    ResFormulario!nofi_nr_documento = Format(XNumDoc, "0000000000")
    XLL_FATURA = FunPegaGuardaUltimo("F")
    XNumDocNovo = Format(XNumDoc, "0000000000")
    
    ResFormulario!nofi_dt_emissao = Adodc1.Recordset.Fields("nofi_dt_emissao")
    ResFormulario!nofi_tx_tipomov = Adodc1.Recordset.Fields("nofi_tx_tipomov")
    
    Select Case Adodc1.Recordset.Fields("nofi_tx_status")
        Case "Previsto"
            ResFormulario!nofi_tx_status = "P"
        Case "Compromissado"
            ResFormulario!nofi_tx_status = "C"
        Case "Realizado"
            ResFormulario!nofi_tx_status = "R"
        Case "Extraviada - Roubo"
            ResFormulario!nofi_tx_status = "E1"
        Case "Extraviada - Perda"
            ResFormulario!nofi_tx_status = "E2"
        Case "Extraviada - Acidentes"
            ResFormulario!nofi_tx_status = "E3"
        Case "Extraviada - Outros"
            ResFormulario!nofi_tx_status = "E9"
        Case "Cancelada - Rasura"
            ResFormulario!nofi_tx_status = "X4"
        Case "Cancelada - Erro Preenchimento"
            ResFormulario!nofi_tx_status = "X5"
        Case "Cancelada - Findo Prazo Validade"
            ResFormulario!nofi_tx_status = "X6"
        Case "Cancelada - Fora da Sequência"
            ResFormulario!nofi_tx_status = "X7"
        Case "Cancelada - Outros"
            ResFormulario!nofi_tx_status = "X8"
    End Select
    
    ResFormulario!focl_cd_forncli = Adodc1.Recordset.Fields("focl_cd_forncli")
    ResFormulario!nofi_tx_serie = Adodc1.Recordset.Fields("nofi_tx_serie")
    ResFormulario!tido_cd_TipoDoc = Adodc1.Recordset.Fields("tido_cd_TipoDoc")
    ResFormulario!nofi_dt_entrada = Adodc1.Recordset.Fields("nofi_dt_entrada")
    ResFormulario!nofi_tx_historico = Adodc1.Recordset.Fields("nofi_tx_historico")
    ResFormulario!nofi_vl_valor = Adodc1.Recordset.Fields("nofi_vl_valor")
    ResFormulario!nofi_tx_distribuir = Adodc1.Recordset.Fields("nofi_tx_distribuir")
    ResFormulario!nofi_nr_fatura = XLL_FATURA
    ResFormulario!nofi_tx_tipofatura = Adodc1.Recordset.Fields("nofi_tx_tipofatura")
    ResFormulario!empr_cd_empresa = PCodEmpresa
    ResFormulario!nofi_nr_DocSubstituido = Adodc1.Recordset.Fields("nofi_nr_documento")
    
    ResFormulario.Update

    Chave = ResFormulario!nofi_cd_notafiscal
    
    ResFormulario.Close
    
    'Atualizar a Nota que está sendo cancelada, informando o nº do documento substituto
    Conexao.Execute "UPDATE NotasFiscais SET nofi_nr_DocSubstituido = '" & Format(XNumDoc, "0000000000") & "' WHERE nofi_cd_notafiscal = " & Adodc1.Recordset.Fields("nofi_cd_notafiscal") & ""
    
    'Abrir os itens na nota de origem e gravar na nova nota
    SubQOpenRecordset XLO_NFANTIGA, "SELECT * FROM ItensNF WHERE nofi_cd_notafiscal = " & Adodc1.Recordset.Fields("nofi_cd_notafiscal") & "", Estatico
        
    While Not XLO_NFANTIGA.EOF
        Conexao.Execute ("INSERT INTO ItensNF (itnf_cd_Codigo, itnf_nr_QtdItens, itnf_tx_Descricao, " & _
                        "itnf_vl_Valor, nofi_cd_NotaFiscal) " & _
                        " VALUES (" & XLO_NFANTIGA!itnf_cd_Codigo & ", " & XLO_NFANTIGA!itnf_nr_QtdItens & "," & _
                        "'" & XLO_NFANTIGA!itnf_tx_Descricao & "', " & FunTrataFloat(XLO_NFANTIGA!itnf_vl_Valor) & ", " & Chave & ")")
        XLO_NFANTIGA.MoveNext
    Wend
    XLO_NFANTIGA.Close
    
    'Abrir os descontos na nota de origem e gravar na nova nota
    SubQOpenRecordset XLO_NFANTIGA, "SELECT * FROM DescontosNF WHERE deen_nr_fatura = " & Adodc1.Recordset.Fields("nofi_nr_fatura") & "", Estatico
        
    While Not XLO_NFANTIGA.EOF
        Conexao.Execute ("INSERT INTO DescontosNF (deen_dt_prevrecolhimento,deen_vl_valor, " & _
                        "desc_cd_desconto, deen_nr_fatura) " & _
                        " VALUES (" & FunNuloData(XLO_NFANTIGA!deen_dt_prevrecolhimento, NomeSgbd) & ", " & FunTrataFloat(XLO_NFANTIGA!deen_vl_valor) & "," & _
                        "" & XLO_NFANTIGA!desc_cd_desconto & ", " & XLL_FATURA & ")")
        XLO_NFANTIGA.MoveNext
    Wend
    XLO_NFANTIGA.Close
    
    'Abrir as Duplicatas na nota de origem e gravar na nova nota
    SubQOpenRecordset XLO_NFANTIGA, "SELECT * FROM Duplicatas WHERE dupl_nr_fatura = " & Adodc1.Recordset.Fields("nofi_nr_fatura") & "", Estatico
        
    While Not XLO_NFANTIGA.EOF
        SubQOpenRecordset XLO_NFATUAL, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata= -1", Dinamico
        
        XLO_NFATUAL.AddNew
        XLO_NFATUAL!dupl_nr_duplicata = XLO_NFANTIGA!dupl_nr_duplicata
        XLO_NFATUAL!dupl_dt_vencimento = XLO_NFANTIGA!dupl_dt_vencimento
        XLO_NFATUAL!dupl_vl_GlosaDevolucao = XLO_NFANTIGA!dupl_vl_GlosaDevolucao
        XLO_NFATUAL!dupl_vl_valor = XLO_NFANTIGA!dupl_vl_valor
        XLO_NFATUAL!dupl_tx_status = XLO_NFANTIGA!dupl_tx_status
        XLO_NFATUAL!dupl_tx_TipoPagRec = XLO_NFANTIGA!dupl_tx_TipoPagRec
        XLO_NFATUAL!dupl_tx_DocPagRec = XLO_NFANTIGA!dupl_tx_DocPagRec
        XLO_NFATUAL!dupl_dt_pagrec = XLO_NFANTIGA!dupl_dt_pagrec
        XLO_NFATUAL!coco_cd_codigo = XLO_NFANTIGA!coco_cd_codigo
        XLO_NFATUAL!dupl_nr_fatura = XLL_FATURA
        XLO_NFATUAL!dupl_tx_debcred = XLO_NFANTIGA!dupl_tx_debcred
                                
        XLO_NFATUAL.Update
        XLL_CODDUPL = XLO_NFATUAL!dupl_cd_Duplicata
        XLO_NFATUAL.Close
                                
        'Copiar Descontos e acréscimos das duplicatas antigas p/ a nova
        SubQOpenRecordset XLO_DESCACRESCDUPLANTIGA, "SELECT * FROM DuplDescAcresc " & _
            " WHERE dupl_cd_Duplicata = " & XLO_NFANTIGA!dupl_cd_Duplicata & "", Estatico

        While Not XLO_DESCACRESCDUPLANTIGA.EOF
            Conexao.Execute "INSERT INTO DuplDescAcresc(dupl_cd_duplicata,deac_cd_descacresc,dude_vl_descacresc) " & _
                            " VALUES (" & XLL_CODDUPL & "," & XLO_NFANTIGA!deac_cd_descacresc & "," & XLO_NFANTIGA!dude_vl_descacresc & ")"
            
            XLO_DESCACRESCDUPLANTIGA.MoveNext
        Wend
        XLO_DESCACRESCDUPLANTIGA.Close
        
        XLO_NFANTIGA.MoveNext
    Wend
    XLO_NFANTIGA.Close
    
    'Abrir as Distribuições na nota de origem e gravar na nova nota
    SubQOpenRecordset XLO_NFANTIGA, "SELECT * FROM Distribuicao WHERE nofi_cd_notafiscal = " & Adodc1.Recordset.Fields("nofi_cd_notafiscal") & "", Estatico
        
    While Not XLO_NFANTIGA.EOF
        Conexao.Execute "INSERT INTO Distribuicao (cere_cd_pcr,plco_cd_conta, " & _
                        "dist_vl_GlosaDevolucao,dist_vl_valor," & _
                        "iden_cd_Projeto,nofi_cd_notafiscal) " & _
                        " VALUES ('" & XLO_NFANTIGA!CERE_CD_PCR & "','" & XLO_NFANTIGA!plco_cd_conta & "'," & _
                        "" & FunTrataFloat(XLO_NFANTIGA!dist_vl_GlosaDevolucao) & "," & FunTrataFloat(XLO_NFANTIGA!dist_vl_valor) & "," & _
                        "" & FunNuloBancoVal(XLO_NFANTIGA!iden_cd_Projeto) & "," & Chave & ")"
        XLO_NFANTIGA.MoveNext
    Wend
    XLO_NFANTIGA.Close
    
'    '***************CONTABILIDADE*******************
'    'Compromissado ou Realizado.Não é Adiantamento nem N. promissória e Exporta p/contabilidade
'    If XGT_TIPOEXPORTACAO = "PC" Then  'Exporta base provisão
'        'Parte do Caixa para registros provisionados
'        SubQOpenRecordset ResFormulario, "SELECT dupl_cd_duplicata, dupl_dt_pagrec, " & _
'                        " dupl_tx_Status " & _
'                        " FROM Duplicatas WHERE dupl_nr_fatura = " & XLL_FATURA & "", Estatico
'        If XFB_PROVISIONA Then
'            SubProvisao XLL_FATURA, DtpEntrada.Value
'        End If
'        While Not ResFormulario.EOF
'            If ResFormulario!dupl_tx_status = "R" Then 'Em se tratando de parcela, só contabiliza qdo. realizado
'                'se a duplicata está sendo cadastrada como realizada ou se alterou para realizada,
'                'não há nenhum problema com a questão de consolidado, porque nesta tela não tem como concolidar.
'                'se a duplicata já era realizada e está sendo alterada, também não há problemas,
'                'porque nesse caso só estará sendo alterado conta e cr
'                'SubBaseCaixaProvisionado ResFormulario!dupl_cd_Duplicata, ResFormulario!dupl_dt_PagRec, False
'                SubContabilizarParcela ResFormulario!dupl_cd_duplicata, ResFormulario!dupl_dt_pagrec, False
'            End If
'            ResFormulario.MoveNext
'        Wend
'        ResFormulario.Close
'    Else 'Exporta base caixa
'        SubQOpenRecordset ResFormulario, "SELECT dupl_cd_duplicata, dupl_dt_pagrec, " & _
'                    " dupl_tx_Status " & _
'                    " FROM Duplicatas WHERE dupl_nr_fatura = " & XLL_FATURA & "", Estatico
'        While Not ResFormulario.EOF
'            If ResFormulario!dupl_tx_status = "R" Then 'Em se tratando de parcela, só contabiliza qdo. realizado
'                'se a duplicata está sendo cadastrada como realizada ou se alterou para realizada,
'                'não há nenhum problema com a questão de consolidado, porque nesta tela não tem como concolidar.
'                'se a duplicata já era realizada e está sendo alterada, também não há problemas,
'                'porque nesse caso só estará sendo alterado conta e cr
'                SubContabilizarParcela ResFormulario!dupl_cd_duplicata, ResFormulario!dupl_dt_pagrec, False
'            End If
'            ResFormulario.MoveNext
'        Wend
'        ResFormulario.Close
'    End If
'    '***********************************************

    Exit Sub
End Sub

Sub subImprimeRecibo(NumRecibo As Double)
  Dim FiltroStatus As String, XCidade As String, XLT_DATAPAGREC As String
  Dim XFornecedor As String, Xhistorico As String
  Dim XRecibo As String, XExtenso As String, XLT_TEMDESC As String
  Dim xsaldo As Single ', Xvalor As Single
  Dim XLF_DA As Double, XLF_DESCNF As Double, xValor As Double, XLF_VLBRUTO As Double
  Dim XLO_DESC As Object
  Dim XLF_VALORGLOSA As Double
  Dim XLT_SQL As String
  Dim XLA_SUBRELATORIO As ADODB.Recordset
  Dim XLO_SUBRELATORIO1 As ADODB.Recordset
  Dim XLO_SUBRELATORIO2 As ADODB.Recordset
  Dim XLO_SUBRELATORIO3 As ADODB.Recordset
  
  TelaNotasFiscais.MousePointer = vbHourglass

  'Preenche os parâmetros a serem passados para o relatório
  XRecibo = CStr(NumRecibo)
  xValor = CStr(TDBGrid1.Columns("Valor"))
  XLF_VLBRUTO = CStr(TDBGrid1.Columns("Valor"))
  XExtenso = funExtenso(TDBGrid1.Columns("Valor"))
  Xhistorico = TDBGrid1.Columns("Histórico")
  XCidade = "Salvador"
  XFornecedor = Adodc1.Recordset.Fields("focl_tx_RazaoSocial")
  XLT_TEMDESC = "N"
  
  XLT_SQL = "SELECT dupl_dt_PagRec FROM DUPLICATAS WHERE dupl_nr_Fatura = " & Adodc1.Recordset.Fields("nofi_nr_Fatura") & " and Not (dupl_dt_pagrec) IS NULL ORDER BY dupl_dt_pagrec DESC"
  SubQOpenRecordset XLO_SUBRELATORIO3, XLT_SQL, Estatico
  If XLT_DATAPAGREC = "" Then
      XLT_DATAPAGREC = Format(Adodc1.Recordset.Fields("nofi_dt_entrada"), "dd/MM/yyyy")
  End If
  
  If Not XLO_SUBRELATORIO3.EOF Then
      XLT_DATAPAGREC = Format(XLO_SUBRELATORIO3!dupl_dt_pagrec, "dd/MM/yyyy")
  End If
  XLO_SUBRELATORIO3.Close
    
  If Not IsNull(Adodc1.Recordset.Fields("nofi_cd_NotaGlosaDev")) Then
      SubQOpenRecordset XLO_SUBRELATORIO3, "SELECT * FROM ConsFINNotasFiscais WHERE nofi_cd_NotaFiscal = " & Adodc1.Recordset.Fields("nofi_cd_NotaGlosaDev") & "", Estatico
      If Not XLO_SUBRELATORIO3.EOF Then
          XLF_VALORGLOSA = XLO_SUBRELATORIO3!nofi_vl_valor
      End If
      XLO_SUBRELATORIO3.Close
  End If
  
  ' FrmVisRelatorios.Caption = "Recibo"
  If Adodc1.Recordset.Fields("nofi_tx_TipoMov") = "S" Then
     'DESC/ACRES
     SubQOpenRecordset XLO_DESC, "Select (sum(Desconto) + sum(Acrescimo)) as DA FROM ConsFINRelFinanceiroDescAcresc WHERE dupl_nr_fatura= " & Adodc1.Recordset.Fields("nofi_nr_fatura"), Estatico
     XLF_DA = XLO_DESC!DA
     If XLF_DA <> 0 Then XLT_TEMDESC = "S"
     XLO_DESC.Close
     'DESCONTOS NF
     SubQOpenRecordset XLO_DESC, "Select sum(deen_vl_valor) as Descontos FROM ConsFINDescontosNFRecibo WHERE deen_nr_fatura= " & Adodc1.Recordset.Fields("nofi_nr_fatura"), Estatico
     If Not XLO_DESC.EOF And Not IsNull(XLO_DESC!Descontos) Then
        XLF_DESCNF = XLO_DESC!Descontos
        XLT_TEMDESC = "S"
     End If
     XLO_DESC.Close
     xValor = CStr(Format(CDbl(TDBGrid1.Columns("Valor")) + XLF_DA - XLF_DESCNF, "standard"))
     XExtenso = funExtenso(CDbl(xValor))

     Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINNotasFiscais WHERE nofi_nr_Fatura = " & Adodc1.Recordset.Fields("nofi_nr_fatura") & "")
     Set XLA_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelFinanceiroDescAcresc")
     Set XLO_SUBRELATORIO2 = ConexaoRelatorio.Execute("SELECT * FROM ConsFINDescontosNFRecibo")
     Set XLO_SUBRELATORIO3 = ConexaoRelatorio.Execute("SELECT * FROM ConsFINDistribCopiaCheque")

     'Abre o relatório
     FrmVisRelatoriosEXT.Caption = "Recibo (Contas a Pagar)"
     Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\ReciboDespesa.rpt")
    
    'Passa o recordset para o relatório
     XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO

     'Ativa os Relatórios
     With XGR_RELATORIO.FormulaFields
       .GetItemByName("Recibo").Text = Chr(34) + XRecibo + Chr(34)
       .GetItemByName("Empresa").Text = Chr(34) + PEmpresa + Chr(34)
       .GetItemByName("Valor").Text = Chr(34) + CStr(Format(xValor, "standard")) + Chr(34)
       '.GetItemByName("ValorBruto").Text = Chr(34) + CStr(Format(XLF_VLBRUTO, "standard")) + Chr(34)
       .GetItemByName("ValorExtenso").Text = Chr(34) + XExtenso + Chr(34)
       .GetItemByName("Cidade").Text = Chr(34) + XCidade + Chr(34)
       .GetItemByName("TemDescAcresc").Text = Chr(34) + XLT_TEMDESC + Chr(34)
     End With
     FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLA_SUBRELATORIO, "Desconto"
     FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO2, "DescontoNF"
     FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO3, "Distribuicao"
     FrmVisRelatoriosEXT.SubVerRelatorio XGR_RELATORIO, ""
  Else
    '/////
     'DESC/ACRES
     SubQOpenRecordset XLO_DESC, "Select (sum(Desconto) + sum(Acrescimo)) as DA FROM ConsFINRelFinanceiroDescAcresc WHERE dupl_nr_fatura= " & Adodc1.Recordset.Fields("nofi_nr_fatura"), Estatico
     XLF_DA = XLO_DESC!DA
     If XLF_DA <> 0 Then XLT_TEMDESC = "S"
     XLO_DESC.Close
     'DESCONTOS NF
     SubQOpenRecordset XLO_DESC, "Select sum(deen_vl_valor) as Descontos FROM ConsFINDescontosNFRecibo WHERE deen_nr_fatura= " & Adodc1.Recordset.Fields("nofi_nr_fatura"), Estatico
     If Not XLO_DESC.EOF And Not IsNull(XLO_DESC!Descontos) Then
        XLF_DESCNF = XLO_DESC!Descontos
        XLT_TEMDESC = "S"
     End If
     XLO_DESC.Close
     XExtenso = funExtenso(CDbl(xValor))
     xValor = CStr(Format(CDbl(TDBGrid1.Columns("Valor")) + XLF_DA - XLF_DESCNF, "standard"))
    '/////
    
     Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINNotasFiscais WHERE nofi_nr_Fatura = " & Adodc1.Recordset.Fields("nofi_nr_fatura") & "")
     Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
     Set XLA_SUBRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINDuplicatas WHERE dupl_nr_Fatura = " & Adodc1.Recordset.Fields("nofi_nr_fatura") & "")
     Set XLO_SUBRELATORIO3 = ConexaoRelatorio.Execute("SELECT * FROM ConsFINDistribCopiaCheque")
     Set XLO_SUBRELATORIO1 = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelFinanceiroDescAcresc")
     Set XLO_SUBRELATORIO2 = ConexaoRelatorio.Execute("SELECT * FROM ConsFINDescontosNFRecibo")
     
     'Abre o relatório
     FrmVisRelatoriosEXT.Caption = "Recibo (Contas a Receber)"
     Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\ReciboReceita.rpt")
    
     'Passa o recordset para o relatório
     XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
     
     'Ativa os Relatórios
     With XGR_RELATORIO.FormulaFields
       .GetItemByName("Recibo").Text = Chr(34) + XRecibo + Chr(34)
       .GetItemByName("Empresa").Text = Chr(34) + CStr(PCodEmpresa) + Chr(34)
       .GetItemByName("Valor").Text = Chr(34) + TDBGrid1.Columns("Valor") + Chr(34)
       .GetItemByName("Glosa").Text = Chr(34) + CStr(XLF_VALORGLOSA) + Chr(34)
       .GetItemByName("ValorExtenso").Text = Chr(34) + XExtenso + Chr(34)
       .GetItemByName("Historico").Text = Chr(34) + Xhistorico + Chr(34)
       .GetItemByName("Cidade").Text = Chr(34) + XCidade + Chr(34)
       .GetItemByName("TemDescAcresc").Text = Chr(34) + XLT_TEMDESC + Chr(34)
       .GetItemByName("Fornecedor").Text = Chr(34) + XFornecedor + Chr(34)
       If XLT_DATAPAGREC <> "" Then
         .GetItemByName("DataPagRec").Text = Chr(34) + Mid(XLT_DATAPAGREC, 1, 2) + " de " + MonthName(CLng(Mid(XLT_DATAPAGREC, 4, 2))) + " de " + Right(XLT_DATAPAGREC, 4) + Chr(34)
       End If
     End With
     FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
     FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLA_SUBRELATORIO, "ContaCorrente"
     FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO3, "Distribuicao"
     FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO1, "Desconto"
     FrmVisRelatoriosEXT.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_SUBRELATORIO2, "DescontoNF"
     FrmVisRelatoriosEXT.SubVerRelatorio XGR_RELATORIO, ""
  End If
  TelaNotasFiscais.MousePointer = vbDefault
End Sub

Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        FRM_ContFil = ContFil
        FRM_Ordem = Ordem
        FRM_Campos_Obrig = Campos_Obrig
        FRM_TipoVar = TipoVar
        FRM_FiltroOrig = FiltroOrig
        FRM_FiltroAtual = FiltroAtual
        FRM_filtra_especial = filtra_especial
        FRM_Tem_Filtro = Tem_Filtro
        FRM_ConTelaOrdem = ConTelaOrdem
        FRM_Quantid = Quantid
        FRM_Filtrou = Filtrou
        FRM_BarraFerramentasPressionada = BarraFerramentasPressionada
        FRM_VariasVezes = VariasVezes
        FRM_XInserir = XInserir
        FRM_XOrigem = XOrigem
        FRM_SQLAtivo = SQLAtivo
        
        ReDim FRM_Filtros(UBound(Filtros, 1), UBound(Filtros, 2))
        ReDim FRM_Ordens(UBound(Ordens, 1)) As Integer
        
        For Count = LBound(Filtros, 1) To UBound(Filtros, 1)
            For Count2 = LBound(Filtros, 2) To UBound(Filtros, 2)
                FRM_Filtros(Count, Count2) = Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(Ordens) To UBound(Ordens)
            FRM_Ordens(Count) = Ordens(Count)
        Next Count
    ElseIf GuardaOUPegaValores = "P" Then  'Regravando os valores relativos a tela atual variáveis de definição da tela
        ContFil = FRM_ContFil
        Ordem = FRM_Ordem
        Campos_Obrig = FRM_Campos_Obrig
        TipoVar = FRM_TipoVar
        FiltroOrig = FRM_FiltroOrig
        FiltroAtual = FRM_FiltroAtual
        filtra_especial = FRM_filtra_especial
        Tem_Filtro = FRM_Tem_Filtro
        ConTelaOrdem = FRM_ConTelaOrdem
        Quantid = FRM_Quantid
        Filtrou = FRM_Filtrou
        BarraFerramentasPressionada = FRM_BarraFerramentasPressionada
        VariasVezes = FRM_VariasVezes
        XInserir = FRM_XInserir
        XOrigem = FRM_XOrigem
        SQLAtivo = FRM_SQLAtivo

        ReDim Filtros(UBound(FRM_Filtros, 1), UBound(FRM_Filtros, 2))
        ReDim Ordens(UBound(FRM_Ordens, 1))
        
        For Count = LBound(FRM_Filtros, 1) To UBound(FRM_Filtros, 1)
            For Count2 = LBound(FRM_Filtros, 2) To UBound(FRM_Filtros, 2)
                Filtros(Count, Count2) = FRM_Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(FRM_Ordens) To UBound(FRM_Ordens)
            Ordens(Count) = FRM_Ordens(Count)
        Next Count
    End If
End Sub

Private Sub subHabilitaBotoes()
    'Objetivo: Habilita os Botões da Tela
    CmdInserir.Enabled = True
    CmdAlterar.Enabled = True
    CmdExcluir.Enabled = True
    CmdSair.Enabled = True
    CmdImprimir.Enabled = True
    CmdOrdem.Enabled = True
    CmdCopiar.Enabled = True
    CmdRecibo.Enabled = True
    CmdDevGlosa.Enabled = True
    If EntSaida = "S" Then
        CmdRecibo.Enabled = True
    End If

    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       Botao_Fil.Enabled = False
    Else
       Botao_Fil.Enabled = True
    End If
End Sub

Private Sub subDesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    Botao_Fil.Enabled = False
    CmdSair.Enabled = False
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
    CmdCopiar.Enabled = False
    CmdRecibo.Enabled = False
    CmdDevGlosa.Enabled = False
End Sub

Private Sub bntRetornarTPFolha_Click()
    XLT_TipoPapel = ""
    PanTipoFolha.Visible = False
End Sub

Private Sub Botao_Fil_Click()
    subDesabilitaBotoes
    
    Set Formulario = TelaNotasFiscais
    subTelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    subTelaValoresGlobais "G"

    If Filtrou = True Then
        subContaReg Adodc1
        'Adodc1.Refresh TesteSubRecarregaDados
        subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    End If
    
    subHabilitaBotoes
    
    If FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = False
       CmdExcluir.Enabled = False
       CmdOrdem.Enabled = False
       CmdImprimir.Enabled = False
    End If
    
    TDBGrid1.SetFocus
End Sub

Private Sub btnConfirmar_Click()
    
    If optPraiadoForte.Value = True Then
        XLT_TipoPapel = "NFServico_1Teste.rpt"
    Else
        XLT_TipoPapel = "NFServico_1.rpt"
    End If
    
End Sub

Private Sub btnConfirmarTpFolha_Click()
    If optPraiadoForte.Value = True Then
    '04/09/09 - Criação de relatório específico para as empresas COND. ENSEADA PRAIA e COND. PORTO para o cliente Costa Andrade.
        If (UCase(PCliente) = "COSTA ANDRADE") And (PCodEmpresa = 68) Then
            XLT_TipoPapel = "NFServico_1PraiaDoForte_ENSPORTO.rpt"
        Else
            XLT_TipoPapel = "NFServico_1PraiaDoForte.rpt"
        End If
    Else
        XLT_TipoPapel = "NFServico_1.rpt"
    End If
    PanTipoFolha.Visible = False
        subImprimeNF 0
End Sub

Private Sub cboLocalizar_Change()
    If cboLocalizar.BoundText <> "" Then
        Adodc1.Recordset.bookmark = cboLocalizar.SelectedItem
    End If
End Sub

Private Sub cmd_ImprimeNFS_Click()
 If UCase(PCliente) = "QUALIDADOS" Then
        CboModelosNF.Clear
        PanModeloNF.Visible = True
        CboModelosNF.AddItem "QualiDados Sede"
        CboModelosNF.AddItem "QualiDados Filial"
        CboModelosNF.AddItem "QualiInfo"
        CboModelosNF.Text = "Selecione"
    ElseIf PCliente = "Costa Andrade" Then
        PanTipoFolha.Visible = True
    End If
End Sub

Private Sub CmdAlterar_Click()
    Dim RESDUPL As Object
    Dim ResDesc As Object
    Dim ResTipoDoc As Object
    Dim xsigla As String
        
    If Adodc1.Recordset.Fields("nofi_tx_status") = "Realizado" Or Adodc1.Recordset.Fields("nofi_tx_status") = "Previsto" Or Adodc1.Recordset.Fields("nofi_tx_status") = "Compromissado" Then
        Chave = Adodc1.Recordset.Fields("nofi_cd_notafiscal")
        NFatura = Adodc1.Recordset.Fields("nofi_nr_fatura")
        If Not IsNull(Adodc1.Recordset.Fields("nofi_tx_controle")) Then
            XControleTransf = Adodc1.Recordset.Fields("nofi_tx_controle")
        End If
        xChave = Adodc1.Recordset.bookmark
        
        SubQOpenRecordset RESDUPL, "SELECT Duplicatas.dupl_cd_duplicata FROM Duplicatas where dupl_nr_fatura =" & NFatura, "Estatico"
        If Not (RESDUPL.BOF And RESDUPL.EOF) Then
            ChaveDp = RESDUPL!dupl_cd_Duplicata
        End If
        RESDUPL.Close
        
        SubQOpenRecordset ResDesc, "SELECT DescontosNF.deen_cd_desconto FROM DescontosNF where deen_nr_fatura =" & NFatura, "Estatico"
        If Not (ResDesc.BOF And ResDesc.EOF) Then
            ChaveD = ResDesc!deen_cd_desconto
        End If
        ResDesc.Close
        
        XInserir = "A"
        XFormulario = "TelaNotasFiscais" 'Inclusão
        
        FrmNotasFiscais.Caption = "Alteração de Contas a Receber"
        
        FrmNotasFiscais.Show 1
        subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
        cboLocalizar.BoundText = Chave
        If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.bookmark = cboLocalizar.SelectedItem
    Else
        MsgBox "O status da nota não permite alteração.", vbInformation, "Atenção"
    End If
End Sub

Private Sub cmdBoleto_Click()
  If Not Adodc1.Recordset.EOF Then
    Chave = Adodc1.Recordset("nofi_cd_notafiscal").Value
    TelaBoleto.Show
  Else
    MsgBox "Você deve cadastrar Notas Fiscais antes de imprimir os boletos.", vbInformation, "Dados Insuficientes"
  End If
End Sub

Private Sub CmdCancelar_Click()
    If Adodc1.Recordset.Fields("nofi_tx_status") = "Cancelada - Rasura" Then
        MsgBox "A nota já está cancelada.", vbInformation, "Dados Insuficientes"
        Exit Sub
    Else
        PanTipoCancelamento.Visible = True
    End If

End Sub


Private Sub CmdConfirmar_Click()
    Dim XLT_STATUS As String
    Dim RESDUPL As ADODB.Recordset
    Dim xNumFat As Long
    Dim XLT_SERVIDOR As String
    Dim XLT_PORTA As String
    Dim XLT_MENSAGEM As String
    Dim XLT_REMETENTE As String
    Dim XNumDoc As String
    Dim XNumIde As String
    Dim XCliente As String
    Dim XLT_SQL As String
    Dim XLO_RECORDSET As New ADODB.Recordset
    
 
    XNumDocNovo = ""
    
    If MsgBox("Deseja gerar a nota substituta?", vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
        subGeraNotaSubstituta
    End If
    
    If dtpCancelamento.Value <> "" Then
        'Alterar o status da nota/duplicata para cancelada
        If OptRasura.Value = True Then
            XLT_STATUS = "X4" 'Rasura
        ElseIf OptErro.Value = True Then
            XLT_STATUS = "X5" 'Erro de Preenchimento
        ElseIf OptPrazoValidade.Value = True Then
            XLT_STATUS = "X6" 'Findo prazo de validade
        ElseIf OptForaSequencia.Value = True Then
            XLT_STATUS = "X7" 'Fora da sequência numérica
        ElseIf OptOutros.Value = True Then
            XLT_STATUS = "X8" 'Outros
        
        If TxtOutrosMotivos.Text <> "" Then
                Conexao.Execute "INSERT INTO NFCanceladaExtraviada (nfce_tx_OutrosMotivos, nofi_cd_notafiscal, nfce_dt_cancelamento)" & _
                                " VALUES ('" & TxtOutrosMotivos.Text & "'," & Adodc1.Recordset.Fields("nofi_cd_notafiscal") & ", " & FunNuloData(dtpCancelamento.Value, NomeSgbd) & ")"
            Else
                MsgBox "Quando o tipo for 'Outros', o motivo é obrigatório.", vbCritical, "ATENÇÃO"
                Exit Sub
            End If
        End If
        
        xNumFat = 0
        If Not IsNull(Adodc1.Recordset.Fields("nofi_nr_fatura")) Then
            xNumFat = Adodc1.Recordset.Fields("nofi_nr_fatura")
        End If
            
        '***************CONTABILIDADE*******************
        'Exclui a parte da contabilidade
        Conexao.Execute "DELETE FROM Lancamentos " & _
                        " WHERE lanc_cd_OrigemFin= " & Adodc1.Recordset.Fields("nofi_cd_NotaFiscal") & "" & _
                        " AND lanc_tx_Origem = 'FN'  " & _
                        " AND empr_cd_empresa = " & Adodc1.Recordset.Fields("empr_cd_empresa") & ""
    
        SubQOpenRecordset RESDUPL, "SELECT * FROM Duplicatas WHERE dupl_nr_Fatura = " & xNumFat & " and dupl_tx_Status='R'", Estatico
        While Not RESDUPL.EOF
            Conexao.Execute "DELETE FROM Lancamentos " & _
                        " WHERE lanc_cd_OrigemFin= " & RESDUPL!dupl_cd_Duplicata & "" & _
                        " AND lanc_tx_Origem = 'FD'  " & _
                        " AND empr_cd_empresa = " & PCodEmpresa & ""
            RESDUPL.MoveNext
        Wend
        RESDUPL.Close
        '***********************************************
            
        Conexao.Execute "UPDATE NotasFiscais SET nofi_tx_Status = '" & XLT_STATUS & "' " & _
            " WHERE nofi_cd_notafiscal = " & Adodc1.Recordset.Fields("nofi_cd_notafiscal") & ""
            
        Conexao.Execute "UPDATE Duplicatas SET dupl_tx_Status = '" & XLT_STATUS & "' " & _
            " WHERE dupl_nr_Fatura = " & Adodc1.Recordset.Fields("nofi_nr_Fatura") & ""
       
     
        If XGB_EMAIL Then
     
            If MsgBox("Alertar por email?", vbYesNo + vbQuestion, "Pergunta") = vbYes Then
                'Email do Remetente - Daniel Coelho 18/05/2011
                XLT_SQL = "SELECT  func_tx_Email FROM Funcionarios WHERE func_tx_Nome LIKE '" & XGT_USUARIO & "'"
                SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
                
                If Not XLO_RECORDSET.EOF Then
                    XLT_REMETENTE = XLO_RECORDSET!func_tx_Email
                Else
                    MsgBox "E-mail não está cadastrado. Favor cadastrar!", vbCritical, "ATENÇÃO"
                    Me.MousePointer = vbDefault
                    XLO_RECORDSET.Close
                End If
                XLO_RECORDSET.Close
                'Número do Documento - Daniel Coelho 18/05/2011
                ' Só esta funcionando quando é inserido uma nota, o problema esta na
                ' variavel Chave que deve ser carregada idependente da inserçao.
                
                XLT_SQL = " SELECT nofi_nr_Documento FROM NotasFiscais WHERE nofi_cd_notafiscal= " & Adodc1.Recordset.Fields("nofi_cd_notafiscal")
                SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
                
                If Not XLO_RECORDSET.EOF Then
                    XNumDoc = XLO_RECORDSET!nofi_nr_documento
                    XLO_RECORDSET.Close
                End If
                
                
                'Pega Identificador  - Daniel Coelho 19/05/2011
                XLT_SQL = " SELECT iden_tx_Descricao FROM Identificadores WHERE iden_cd_Projeto = (SELECT TOP 1 iden_cd_projeto FROM Distribuicao WHERE nofi_cd_notafiscal = " & Adodc1.Recordset.Fields("nofi_cd_notafiscal") & ")"
                SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
                
                If Not XLO_RECORDSET.EOF Then
                    XNumIde = XLO_RECORDSET!iden_tx_descricao
                    XLO_RECORDSET.Close
                End If
        
                'Pega as informaçõe para o corpo do email  - Daniel Coelho 18/05/2011
                 XLT_MENSAGEM = "Notificação  de Cancelamento da Nota Fiscal nº " & XNumDoc & vbCrLf & _
                                "Cliente: " & TDBGrid1.Columns("Cliente").Text & vbCrLf & _
                                "Identificador: " & XNumIde & vbCrLf & _
                                "Valor: R$ " & TDBGrid1.Columns("Valor").Text & _
                                IIf(XNumDocNovo <> "", vbCrLf & "Nova Nota: " & XNumDocNovo, "")
    
                'Notifica alterações e envia email - Daniel Coelho 18/05/2011
                With FrmEnviarEmail
                    .Servidor = XLT_SERVIDOR
                    .Porta = XLT_PORTA
                    .Assunto = "Notificação de Cacelamento da Nota Fiscal nº: " & XNumDoc & " Cliente: " & TDBGrid1.Columns("Cliente").Text
                    .Mensagem = XLT_MENSAGEM
                    .Remetente = XLT_REMETENTE
                    
                    .Show vbModal
                End With
            End If
        End If
    
        XNumDocNovo = ""
        
        PanTipoCancelamento.Visible = False
        
        subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
        
    Else
        MsgBox "A data é obrigatória.", vbInformation, "ATENÇÃO"
    End If
   
End Sub



Private Sub CmdDevGlosa_Click()
    If Adodc1.Recordset.Fields("nofi_tx_status") = "Compromissado" Then
        Chave = Adodc1.Recordset.Fields("nofi_cd_notafiscal")
        NFatura = Adodc1.Recordset.Fields("nofi_nr_fatura")
        If Not IsNull(Adodc1.Recordset.Fields("nofi_cd_NotaGlosaDev")) Then
            ChaveGlosaDev = Adodc1.Recordset.Fields("nofi_cd_NotaGlosaDev")
            XInserir = "A"
        Else
            ChaveGlosaDev = -1
            XInserir = "I"
        End If
        
        If EntSaida = "E" Then
            FrmGlosaDevolucao.Caption = "Cadastro de Glosas"
        End If
        
        XFormulario = "TelaNotasFiscais"
        FrmGlosaDevolucao.Show 1
        subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
       ' If Chave <> -1 Then
            cboLocalizar.BoundText = Chave
            Adodc1.Recordset.bookmark = cboLocalizar.SelectedItem
       ' End If
    Else
        MsgBox "O Status da Nota deve ser Compromissado.", vbCritical, "ATENÇÃO"
        Exit Sub
    End If
End Sub

Private Sub CmdCopiar_Click()
    Dim RESDUPL As Object
    Dim ResTipo As Object
    Dim ResTipoDoc As Object
    Dim XTipo As String
    Dim xsigla As String
    Dim XLL_FATURA As Long
    Dim XLT_NUMDOC As String
    Dim XLO_NOTAORIGEM As ADODB.Recordset
    Dim XLO_NOTAATUAL As ADODB.Recordset
    Dim XLO_CHECAR As ADODB.Recordset
        
          'Inicializa variáveis de log - Larissa 25/06/2008
    ReDim XFV_VETORLOG(50) As Variant 'linha de código alterada em 29/01/09 - Patrícia. Anterior:ReDim XFV_VETORLOG(31) As Variant
    XFT_CONTADORLOG = 0
    
    'NOTA FISCAL
    ReDim XFM_MATRIZNOTAFISCAL(9, 2) As Variant
    
        
    'Nome dos campos da nota fiscal
    XFM_MATRIZNOTAFISCAL(0, 0) = "Nº Doc"
    XFM_MATRIZNOTAFISCAL(1, 0) = "Num Fatura"
    XFM_MATRIZNOTAFISCAL(2, 0) = "Valor"
    XFM_MATRIZNOTAFISCAL(3, 0) = "Serie"
    XFM_MATRIZNOTAFISCAL(4, 0) = "Status"
    XFM_MATRIZNOTAFISCAL(5, 0) = "Tipo Doc."
    XFM_MATRIZNOTAFISCAL(6, 0) = "Data Competencia" 'Data de entrada da nota no sistema
    XFM_MATRIZNOTAFISCAL(7, 0) = "Data Emissão"  'Data de emissão da nota
    XFM_MATRIZNOTAFISCAL(8, 0) = "Historico"
    
    Conexao.BeginTrans

    '******Gera Novo nº documento********
    SubQOpenRecordset XLO_CHECAR, "SELECT * FROM Empresas WHERE empr_cd_Empresa = " & PCodEmpresa, Dinamico
        
    XLT_NUMDOC = FunNuloVal(XLO_CHECAR!empr_nr_DocQualifats) + 1
    XLO_CHECAR!empr_nr_DocQualifats = (XLO_CHECAR!empr_nr_DocQualifats + 1)
      
    XLO_CHECAR.Update
    XLO_CHECAR.Close
    '************************************
    XLT_NUMDOC = Format(XLT_NUMDOC, "0000000000")
    XLL_FATURA = FunPegaGuardaUltimo("F")

    'Abre a nota que será copiada
    SubQOpenRecordset XLO_NOTAORIGEM, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= " & Adodc1.Recordset.Fields("nofi_cd_notafiscal") & "", Estatico
       
    SubQOpenRecordset XLO_NOTAATUAL, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
    XLO_NOTAATUAL.AddNew
    
    XLO_NOTAATUAL!nofi_dt_emissao = Format(Now, "dd/MM/yyyy")
    XLO_NOTAATUAL!nofi_tx_tipomov = XLO_NOTAORIGEM!nofi_tx_tipomov
    XLO_NOTAATUAL!nofi_tx_status = "C"
    XLO_NOTAATUAL!focl_cd_forncli = XLO_NOTAORIGEM!focl_cd_forncli
    XLO_NOTAATUAL!nofi_tx_serie = XLO_NOTAORIGEM!nofi_tx_serie
    XLO_NOTAATUAL!tido_cd_TipoDoc = XLO_NOTAORIGEM!tido_cd_TipoDoc
    XLO_NOTAATUAL!nofi_dt_entrada = Format(Now, "dd/MM/yyyy")
    XLO_NOTAATUAL!nofi_tx_historico = XLO_NOTAORIGEM!nofi_tx_historico
    XLO_NOTAATUAL!nofi_vl_valor = XLO_NOTAORIGEM!nofi_vl_valor
    XLO_NOTAATUAL!nofi_tx_distribuir = XLO_NOTAORIGEM!nofi_tx_distribuir
    XLO_NOTAATUAL!nofi_nr_fatura = XLL_FATURA
    XLO_NOTAATUAL!nofi_nr_documento = XLT_NUMDOC
    XLO_NOTAATUAL!nofi_tx_tipofatura = XLO_NOTAORIGEM!nofi_tx_tipofatura
    XLO_NOTAATUAL!empr_cd_empresa = XLO_NOTAORIGEM!empr_cd_empresa
    XLO_NOTAATUAL!cofa_cd_codigo = XLO_NOTAORIGEM!cofa_cd_codigo
    XLO_NOTAATUAL!nofi_tx_observacao = XLO_NOTAORIGEM!nofi_tx_observacao
    XLO_NOTAATUAL.Update

    Chave = XLO_NOTAATUAL!nofi_cd_notafiscal
    
    
    'Nº de Doc e Nº de Fatura que foi gerado pelo sistema:
    XFM_MATRIZNOTAFISCAL(0, 1) = XLT_NUMDOC
    XFM_MATRIZNOTAFISCAL(1, 1) = XLL_FATURA
    XFM_MATRIZNOTAFISCAL(2, 1) = Format$(FunNuloVal(XLO_NOTAORIGEM!nofi_vl_valor), "##,##0.00")
    XFM_MATRIZNOTAFISCAL(3, 1) = XLO_NOTAORIGEM!nofi_tx_serie
    XFM_MATRIZNOTAFISCAL(4, 1) = "C"
    XFM_MATRIZNOTAFISCAL(5, 1) = "NFFS"
    XFM_MATRIZNOTAFISCAL(6, 1) = Format(Now, "dd/MM/yyyy")
    XFM_MATRIZNOTAFISCAL(7, 1) = Format(Now, "dd/MM/yyyy")
    XFM_MATRIZNOTAFISCAL(8, 1) = XLO_NOTAORIGEM!nofi_tx_historico
    If EntSaida = "E" Then XFT_LOG = funCriaDescricaoLog(XFM_MATRIZNOTAFISCAL, COPIAR, NOTAFISCAL_RECEBER)
    
    XFV_VETORLOG(XFT_CONTADORLOG) = XFT_LOG
    XFT_CONTADORLOG = XFT_CONTADORLOG + 1
        
          
    '***************************** GRAVA LOG NO BANCO **********************************
    Dim aux As Integer
    Dim inicioLog As String
    Dim fimLog As String
    Dim Cont As Integer
    
    For Cont = 0 To (XFT_CONTADORLOG - 1)
        XFT_LOG = XFV_VETORLOG(Cont)
        
        'No caso de cadastro de nota fiscal, insere o número da nota fiscal gerado
        If XInserir = "I" Then
            aux = InStr(1, XFT_LOG, "NOTA FISCAL:", vbTextCompare)
            If aux > 0 Then
                aux = aux + 12
                inicioLog = Mid(XFT_LOG, 1, aux) + XLT_NUMDOC
                fimLog = Mid(XFT_LOG, aux, Len(XFT_LOG) - aux)
                XFT_LOG = inicioLog + fimLog
            End If
        End If
        
        If EntSaida = "E" Then Call subRegistraLog("TelaNotasFiscais", "2", XFT_LOG)
        
    Next
    
    '************************** FIM GRAVA LOG NO BANCO **********************************
   
   
   
    XLO_NOTAATUAL.Close
    XLO_NOTAORIGEM.Close
              
    'Itens da Nota Fiscal
    SubQOpenRecordset XLO_NOTAORIGEM, "SELECT * FROM ItensNF WHERE nofi_cd_notafiscal= " & Adodc1.Recordset.Fields("nofi_cd_notafiscal") & "", Estatico
    While Not XLO_NOTAORIGEM.EOF
        SubQOpenRecordset XLO_NOTAATUAL, "SELECT * FROM ItensNF WHERE itnf_cd_Codigo= -1", Dinamico
        XLO_NOTAATUAL.AddNew
            
        XLO_NOTAATUAL!itnf_cd_Codigo = XLO_NOTAORIGEM!itnf_cd_Codigo
        XLO_NOTAATUAL!itnf_nr_QtdItens = XLO_NOTAORIGEM!itnf_nr_QtdItens
        XLO_NOTAATUAL!itnf_tx_Descricao = XLO_NOTAORIGEM!itnf_tx_Descricao
        XLO_NOTAATUAL!itnf_vl_Valor = XLO_NOTAORIGEM!itnf_vl_Valor
        XLO_NOTAATUAL!nofi_cd_notafiscal = Chave
        XLO_NOTAATUAL.Update
        XLO_NOTAATUAL.Close
                
        XLO_NOTAORIGEM.MoveNext
    Wend
        
    XLO_NOTAORIGEM.Close
               
    'Descontos - Alterado para permitir o cálculo do desconto quando a nota for copiada
    SubQOpenRecordset XLO_NOTAORIGEM, "SELECT * FROM DescontosNF WHERE deen_nr_Fatura= " & Adodc1.Recordset.Fields("nofi_nr_Fatura") & "", Estatico
    While Not XLO_NOTAORIGEM.EOF
        SubQOpenRecordset XLO_NOTAATUAL, "SELECT * FROM DescontosNF WHERE desc_cd_desconto= -1", Dinamico
        XLO_NOTAATUAL.AddNew

        XLO_NOTAATUAL!deen_dt_prevrecolhimento = Format(Now, "dd/MM/yyyy")
        XLO_NOTAATUAL!deen_vl_valor = XLO_NOTAORIGEM!deen_vl_valor
        XLO_NOTAATUAL!desc_cd_desconto = XLO_NOTAORIGEM!desc_cd_desconto
        XLO_NOTAATUAL!deen_nr_fatura = XLL_FATURA
        XLO_NOTAATUAL.Update
        XLO_NOTAATUAL.Close

        XLO_NOTAORIGEM.MoveNext
    Wend

    XLO_NOTAORIGEM.Close
                 
    'Duplicatas
    SubQOpenRecordset XLO_NOTAORIGEM, "SELECT * FROM Duplicatas WHERE dupl_nr_Fatura= " & Adodc1.Recordset.Fields("nofi_nr_Fatura") & "", Estatico
    While Not XLO_NOTAORIGEM.EOF
        SubQOpenRecordset XLO_NOTAATUAL, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata= -1", Dinamico
        XLO_NOTAATUAL.AddNew
            
        XLO_NOTAATUAL!dupl_nr_duplicata = XLO_NOTAORIGEM!dupl_nr_duplicata
        XLO_NOTAATUAL!dupl_dt_vencimento = Format(Now, "dd/MM/yyyy")
        XLO_NOTAATUAL!dupl_vl_GlosaDevolucao = XLO_NOTAORIGEM!dupl_vl_GlosaDevolucao
        XLO_NOTAATUAL!dupl_vl_valor = XLO_NOTAORIGEM!dupl_vl_valor
        XLO_NOTAATUAL!dupl_tx_status = "C"
        XLO_NOTAATUAL!dupl_tx_TipoPagRec = XLO_NOTAORIGEM!dupl_tx_TipoPagRec
        XLO_NOTAATUAL!coco_cd_codigo = XLO_NOTAORIGEM!coco_cd_codigo
        XLO_NOTAATUAL!dupl_nr_fatura = XLO_NOTAORIGEM!dupl_nr_fatura
        XLO_NOTAATUAL!dupl_tx_debcred = XLO_NOTAORIGEM!dupl_tx_debcred
        XLO_NOTAATUAL!dupl_nr_fatura = XLL_FATURA
        XLO_NOTAATUAL.Update
        XLO_NOTAATUAL.Close
            
        XLO_NOTAORIGEM.MoveNext
    Wend
    
    XLO_NOTAORIGEM.Close
        
    'Distribuição
    SubQOpenRecordset XLO_NOTAORIGEM, "SELECT * FROM Distribuicao WHERE nofi_cd_notafiscal= " & Adodc1.Recordset.Fields("nofi_cd_notafiscal") & "", Estatico
    While Not XLO_NOTAORIGEM.EOF
        SubQOpenRecordset XLO_NOTAATUAL, "SELECT * FROM Distribuicao WHERE nofi_cd_notafiscal= -1", Dinamico
        XLO_NOTAATUAL.AddNew
            
        XLO_NOTAATUAL!CERE_CD_PCR = XLO_NOTAORIGEM!CERE_CD_PCR
        XLO_NOTAATUAL!plco_cd_conta = XLO_NOTAORIGEM!plco_cd_conta
        XLO_NOTAATUAL!dist_vl_GlosaDevolucao = XLO_NOTAORIGEM!dist_vl_GlosaDevolucao
        XLO_NOTAATUAL!dist_vl_valor = XLO_NOTAORIGEM!dist_vl_valor
        XLO_NOTAATUAL!iden_cd_Projeto = XLO_NOTAORIGEM!iden_cd_Projeto
        XLO_NOTAATUAL!nofi_cd_notafiscal = Chave
        XLO_NOTAATUAL.Update
        XLO_NOTAATUAL.Close
        
        XLO_NOTAORIGEM.MoveNext
    Wend
            
    XLO_NOTAORIGEM.Close
    
    Conexao.CommitTrans
    
    '***************CONTABILIDADE*******************
    'Provisionar, se for o caso
    '***********************************************

    'Chamar a tela de alteração com o registro que acabou de ser copiado
    xChave = Adodc1.Recordset.bookmark
    NFatura = XLL_FATURA
    XInserir = "A"
    XCopiar = "C"
    
    SubQOpenRecordset XLO_NOTAATUAL, "SELECT Duplicatas.dupl_cd_duplicata FROM Duplicatas where dupl_nr_fatura =" & XLL_FATURA, "Estatico"
    If Not (XLO_NOTAATUAL.BOF And XLO_NOTAATUAL.EOF) Then
        ChaveDp = XLO_NOTAATUAL!dupl_cd_Duplicata
    End If
    XLO_NOTAATUAL.Close
    
    SubQOpenRecordset XLO_NOTAATUAL, "SELECT DescontosNF.deen_cd_desconto FROM DescontosNF where deen_nr_fatura =" & XLL_FATURA, "Estatico"
    If Not (XLO_NOTAATUAL.BOF And XLO_NOTAATUAL.EOF) Then
        ChaveD = XLO_NOTAATUAL!deen_cd_desconto
    End If
    XLO_NOTAATUAL.Close
    
    XFormulario = "TelaNotasFiscais"
    FrmNotasFiscais.Caption = "Alteração de Contas a Receber"
    
    FrmNotasFiscais.Show 1
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.bookmark = cboLocalizar.SelectedItem
End Sub

Private Sub CmdExcluir_Click()
   Dim opcao As Integer
   Dim opcao2 As Integer
   Dim Houve_Erro As Integer
   Dim RESDUPL As Object
   Dim ResNF As Object
   Dim DocNF As Object
   Dim xNumFat As Long, XLL_FATGLOSA As Long
   Dim ResTipoDoc As Object
   Dim xdarfdam As String, xsigla As String
   Dim XData As String
   Dim Posicao As Variant
   Houve_Erro = False
    
   subDesabilitaBotoes
       
   Posicao = Adodc1.Recordset.bookmark

   xNumFat = 0
   If Not IsNull(Adodc1.Recordset.Fields("nofi_nr_fatura")) Then
        xNumFat = Adodc1.Recordset.Fields("nofi_nr_fatura")
   End If
   
   '***************CONTABILIDADE*******************
   'verificar se possui módulo de contabilidade e  exporta base provisão
   If XGB_PQUALICONT Then
        If XGT_TIPOEXPORTACAO = "PC" Then
            If funMesFechado(Adodc1.Recordset.Fields("nofi_dt_entrada")) <> "A" Then
                MsgBox "Não é possível excluir a Nota selecionada, pois o mês contábil já foi fechado. " _
                    + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
                Exit Sub
            End If
        Else
            SubQOpenRecordset RESDUPL, "SELECT * FROM Duplicatas WHERE dupl_nr_Fatura = " & xNumFat & " and dupl_tx_Status='R'", Estatico
            While Not RESDUPL.EOF
                If funMesFechado(RESDUPL!dupl_dt_pagrec) <> "A" Then
                    MsgBox "Não é possível excluir a Nota selecionada, pois existem parcelas na contabilidade cujo mês contábil já foi fechado. " _
                        + Chr(13) + "Entre em contato com a Contabilidade.", vbCritical, "ATENÇÃO"
                    Exit Sub
                End If
                RESDUPL.MoveNext
            Wend
            RESDUPL.Close
        End If
   End If
   '***********************************************
   
   If Adodc1.Recordset.Fields("nofi_tx_status") <> "R" Or Adodc1.Recordset.Fields("nofi_tx_contabil") <> "S" Then
        'Verifica se existe alguma duplicata REALIZADA, se sim não deve permitir apagar a nota
        'If Not IsNull(Adodc1.Recordset.Fields("focl_cd_forncli")) Then 'Não é necessário verificar as dupl. p/ um transf. bancária
        SubQOpenRecordset RESDUPL, "SELECT * FROM Duplicatas WHERE dupl_nr_fatura = " & Adodc1.Recordset.Fields("nofi_nr_fatura") & " AND dupl_tx_status = 'R'", "Estatico"
        If Not (RESDUPL.BOF And RESDUPL.EOF) Then
            MsgBox "A Nota Fiscal não pode ser excluída pois existem duplicatas com Status = 'Realizado' vinculadas a ela.", vbCritical, "ATENÇÃO"
            RESDUPL.Close
            subHabilitaBotoes
            Exit Sub
        End If
        RESDUPL.Close
        
        opcao = MsgBox("Confirma Remoção do Registro ?", vbCritical + vbYesNo, "CUIDADO")
               
        If opcao = 6 Then  'Confirma exclusão
            On Error GoTo RotuloErro
            
            SubQOpenRecordset DocNF, "SELECT * FROM DocumentosNotasFiscais WHERE nofi_cd_notafiscal = " & Adodc1.Recordset.Fields("nofi_cd_notafiscal"), "Estatico"
            
            If Not (DocNF.EOF) Then
                opcao2 = MsgBox("Existem Documentos Anexados Que Estão Vinculados a Esse Registro. Confirma a Exclusão?", vbCritical + vbYesNo, "CUIDADO")
        
                If opcao2 = 6 Then 'Confirma Exclusão
                    On Error GoTo RotuloErro
                    
                    '***************DOCUMENTOS ANEXADOS*******************
                    Conexao.Execute "DELETE FROM DocumentosNotasFiscais WHERE nofi_cd_notafiscal = " & Adodc1.Recordset.Fields("nofi_cd_notafiscal")
                    
                End If
            End If
            '***************CONTABILIDADE*******************
            'Exclui a parte da contabilidade
            Conexao.Execute "DELETE FROM Lancamentos " & _
                             " WHERE lanc_cd_OrigemFin= " & Adodc1.Recordset.Fields("nofi_cd_NotaFiscal") & "" & _
                             " AND lanc_tx_Origem = 'FN'  " & _
                             " AND empr_cd_empresa = " & Adodc1.Recordset.Fields("empr_cd_empresa") & ""
    
            SubQOpenRecordset RESDUPL, "SELECT * FROM Duplicatas WHERE dupl_nr_Fatura = " & xNumFat & " and dupl_tx_Status='R'", Estatico
            While Not RESDUPL.EOF
                Conexao.Execute "DELETE FROM Lancamentos " & _
                            " WHERE lanc_cd_OrigemFin= " & RESDUPL!dupl_cd_Duplicata & "" & _
                            " AND lanc_tx_Origem = 'FD'  " & _
                            " AND empr_cd_empresa = " & PCodEmpresa & ""
                RESDUPL.MoveNext
            Wend
            RESDUPL.Close
            '***********************************************
    
            'Verifcar se existe uma devolução ou glosa
            If Not IsNull(Adodc1.Recordset.Fields("nofi_cd_NotaGlosaDev")) Then
                ' Pegar Nº da Fatura da Nota de Glosa para apagar as duplicatas
                SubQOpenRecordset ResNF, "SELECT nofi_nr_fatura FROM NotasFiscais WHERE nofi_cd_notafiscal = " & Adodc1.Recordset.Fields("nofi_cd_NotaGlosaDev") & "", Estatico
                Conexao.Execute "DELETE FROM Duplicatas WHERE dupl_nr_fatura = " & ResNF!nofi_nr_fatura
                
                ResNF.Close
                Conexao.Execute "DELETE FROM Distribuicao WHERE nofi_cd_notafiscal=" & Adodc1.Recordset.Fields("nofi_cd_NotaGlosaDev")
                Conexao.Execute "DELETE FROM NotasFiscais WHERE nofi_cd_notafiscal=" & Adodc1.Recordset.Fields("nofi_cd_NotaGlosaDev")
            End If
            If xNumFat <> 0 Then
                 'Conexao.Execute "DELETE dupldescacresc FROM dupldescacresc,duplicatas where duplicatas.dupl_cd_duplicata = Dupldescacresc.dupl_cd_duplicata and dupl_nr_fatura= " & Str(xNumFat)
                 Conexao.Execute "DELETE FROM Duplicatas WHERE dupl_nr_fatura = " & Str(xNumFat)
                 Conexao.Execute "DELETE FROM DescontosNF WHERE deen_nr_fatura = " & Str(xNumFat)
            End If
            Conexao.Execute "DELETE FROM Distribuicao WHERE nofi_cd_notafiscal=" & Adodc1.Recordset.Fields("nofi_cd_notafiscal")
            Conexao.Execute "DELETE FROM NotasFiscais WHERE nofi_cd_notafiscal=" & Adodc1.Recordset.Fields("nofi_cd_notafiscal")
    
            If Houve_Erro = False Then
                Adodc1.Refresh
                MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
                If ContFil <> 0 Then
                   subContaReg Adodc1
                End If
            End If
            subHabilitaBotoes
            If FunTabelaVazia(Adodc1) Then
               CmdAlterar.Enabled = False
               CmdExcluir.Enabled = False
               CmdImprimir.Enabled = False
               CmdOrdem.Enabled = False
               CmdCopiar.Enabled = False
               CmdRecibo.Enabled = False
            End If
            'Posicionando o cursor no próximo ou no anterior
            If Posicao > 1 Then
                Adodc1.Recordset.bookmark = Posicao - 1
            Else
                subHabilitaBotoes
            End If
        Else
           subHabilitaBotoes
        End If
    ElseIf Adodc1.Recordset.Fields("nofi_tx_status") = "R" Then
        MsgBox "A Nota Fiscal não pode ser excluída pois seu Status = 'Realizado'!", vbCritical, "ATENÇÃO"
        Exit Sub
    ElseIf Adodc1.Recordset.Fields("nofi_tx_contabil") = "S" Then 'Uma nota não realizada pode ser exportada?
        MsgBox "A Nota Fiscal não pode ser excluída pois já foi exportada para a Contabilidade!", vbCritical, "ATENÇÃO"
        Exit Sub
    End If
    
    cboLocalizar.Text = ""
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
    TDBGrid1.Col = 0
    Exit Sub
    
RotuloErro:
    Houve_Erro = True
    funTrataErros (ComMensagem)
    Resume Next
          
End Sub

Private Sub cmdExtraviada_Click()
    PanExtravio.Visible = True
End Sub

Private Sub CmdImprimir_Click()
    Call subImprimeListagemGRID(2, TDBGrid1.PrintInfo, "Listagem de Contas a Receber")
End Sub

Private Sub CmdInserir_Click()
    
    Chave = -1
    ChaveD = -1
    ChaveDp = -1
    NFatura = -1
    XInserir = "I"
    
    If Not FunTabelaVazia(Adodc1) Then
       CmdAlterar.Enabled = True
       CmdExcluir.Enabled = True
       CmdImprimir.Enabled = True
       CmdOrdem.Enabled = True
    End If
    If EntSaida = "E" Then
        FrmNotasFiscais.Caption = "Cadastro de Contas a Receber"
    End If
    XFormulario = "TelaNotasFiscais"
    FrmNotasFiscais.Show 1
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    If Chave <> -1 Then
        cboLocalizar.BoundText = Chave
        If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.bookmark = cboLocalizar.SelectedItem
    End If
End Sub

Private Sub CmdOrdem_Click()
    
    subDesabilitaBotoes
    subTelaValoresGlobais "P"
    TelaOrdem.Show 1
    subTelaValoresGlobais "G"
    subHabilitaBotoes
    
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ": "
    cboLocalizar.ListField = xLocalCampo
    cboLocalizar.Text = ""
    
    TDBGrid1.SetFocus
    
End Sub

Private Sub CmdRecibo_Click()
    Dim ResTipoDoc As Object
    Dim ResControle As Object
    Dim codnota As Integer
    Dim XControle As Integer
   
    SubQOpenRecordset ResTipoDoc, "SELECT NotasFiscais.nofi_cd_notafiscal, NotasFiscais.nofi_tx_controle, NotasFiscais.tido_cd_tipodoc, tipodocumentos.tido_cd_tipodoc, tipodocumentos.tido_tx_recibo FROM NotasFiscais, TipoDocumentos WHERE NotasFiscais.tido_cd_tipodoc = TipoDocumentos.tido_cd_tipodoc and notasfiscais.nofi_cd_notafiscal = " & Adodc1.Recordset.Fields("nofi_cd_notafiscal"), "Dinamico" 'Alteração em 09/02/09 - Patrícia. Substuição de "Estatico" para "Dinamico"
    If ResTipoDoc!tido_tx_recibo = "1" Then
        If IsNull(ResTipoDoc!nofi_tx_controle) Then
            'Emitir o recibo e gera o nº de controle
            If MsgBox("Confirma emissão do Recibo?", vbQuestion + vbOKCancel, "ATENÇÃO") = vbOK Then
                ResTipoDoc!nofi_tx_controle = CStr(FunPegaGuardaUltimo("R"))
                subImprimeRecibo (ResTipoDoc!nofi_tx_controle)
              Else
                Exit Sub
            End If
        Else
            If MsgBox("O recibo já foi emitido. Deseja reemitir ?", vbYesNo + vbCritical, "ATENÇÃO") = vbYes Then
                'Reemitir sem gerar um novo número de controle
                subImprimeRecibo (ResTipoDoc!nofi_tx_controle)
            Else
                Exit Sub
            End If
        End If
        ResTipoDoc.Update
    Else
        MsgBox "Este tipo de Documento não permite a emissão de Recibo", vbCritical, "ATENÇÃO"
    End If
    ResTipoDoc.Close
End Sub
    
Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub

Private Sub CmdTransBancaria_Click()

    If Not FunVerifica_Permissao("FrmTransfBancaria", "1") Then Exit Sub
    
    If Adodc1.Recordset.Fields("nofi_tx_status") = "Realizado" Or Adodc1.Recordset.Fields("nofi_tx_status") = "Previsto" Or Adodc1.Recordset.Fields("nofi_tx_status") = "Compromissado" Then
    
        NFatura = Adodc1.Recordset.Fields("nofi_nr_fatura")
        XFormulario = "FrmTransfBancaria(TelaNotasFiscais)"
        FrmTransfBancaria.Show 1
    
    Else
        MsgBox "O status da nota não permite alteração.", vbInformation, "Atenção"
    End If

End Sub

Private Sub Command1_Click()
    PanTipoCancelamento.Visible = False
End Sub

Private Sub Command2_Click()
    PanExtravio.Visible = False
End Sub


Private Sub Command3_Click()
    Dim XLT_STATUS As String

    'Alterar o status da nota/duplicata para cancelada
    If OptRoubo.Value = True Then
        XLT_STATUS = "E1" 'Roubo
    ElseIf OptPerda.Value = True Then
        XLT_STATUS = "E2" 'Perda
    ElseIf OptAcidentes.Value = True Then
        XLT_STATUS = "E3" 'Acidentes
    ElseIf OptOutros.Value = True Then
        XLT_STATUS = "E9" 'Outros
    End If
        
    Conexao.Execute "UPDATE NotasFiscais SET nofi_tx_Status = '" & XLT_STATUS & "' " & _
        " WHERE nofi_cd_notafiscal = " & Adodc1.Recordset.Fields("nofi_cd_notafiscal") & ""
        
    Conexao.Execute "UPDATE Duplicatas SET dupl_tx_Status = '" & XLT_STATUS & "' " & _
        " WHERE dupl_nr_Fatura = " & Adodc1.Recordset.Fields("nofi_nr_Fatura") & ""

    PanExtravio.Visible = False
    
    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
End Sub

Private Sub Command5_Click()
    PanModeloNF.Visible = False
End Sub

Private Sub Command6_Click()
    If CboModelosNF.Text = "QualiDados Sede" Then
        PanModeloNF.Visible = False
        subImprimeNF 1
    ElseIf CboModelosNF.Text = "QualiDados Filial" Then
        PanModeloNF.Visible = False
        subImprimeNF 2
    ElseIf CboModelosNF.Text = "QualiInfo" Then
        PanModeloNF.Visible = False
        subImprimeNF 3
    Else
        MsgBox "Escolha um dos três modelos.", vbCritical, "ATENÇÃO"
    End If
End Sub

Private Sub Form_Resize()
  subAjustaTelaGeral Me
End Sub

Private Sub OptAcidentes_Click()
    FraOutros.Enabled = False
    FraOcorrencia.Enabled = True
End Sub

Private Sub OptOutros_Click()
    If OptOutros.Value = True Then
        FrmMotivo.Enabled = True
    End If
End Sub

Private Sub OptOutros2_Click()
    FraOutros.Enabled = True
    FraOcorrencia.Enabled = False
End Sub

Private Sub OptPerda_Click()
    FraOutros.Enabled = False
    FraOcorrencia.Enabled = True
End Sub

Private Sub OptRoubo_Click()
    FraOutros.Enabled = False
    FraOcorrencia.Enabled = True
End Sub


Private Sub TDBGrid1_DblClick()
    CmdAlterar_Click
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
  cboLocalizar.Text = ""
  If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
     Set Formulario = TelaNotasFiscais
     subTelaValoresGlobais "P"
     FunExecutaFiltro Adodc1, Formulario, x
     subTelaValoresGlobais "G"
  End If
  
  subHabilitaBotoes
  
  If FunTabelaVazia(Adodc1) = True Then
     CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False 'Desabilita o botão Excluir
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
  End If
  
End Sub

Private Sub Form_Activate()
    Set Formulario = TelaNotasFiscais
    
    If Not PrimeiraVez Then
         subTelaValoresGlobais "P"
    Else
        Adodc1.Recordset.Find "nofi_dt_entrada >=" & Format$(Now, "DD/MM/YY")
        If Adodc1.Recordset.EOF And Not FunTabelaVazia(Adodc1) Then
            Adodc1.Recordset.MoveLast
        End If
    End If
     
    PrimeiraVez = False
    
    MdiPrincipal.BarraStatus.Panels(3).Text = CStr(Adodc1.Recordset.RecordCount) + "/" + CStr(Adodc1.Recordset.RecordCount)
End Sub

Private Sub Form_Load()
  Set Formulario = TelaNotasFiscais
  
  'Call subAjustaTelaLoc
  Me.Left = 0
  Me.Top = 0
  Me.Width = MdiPrincipal.ScaleWidth
  Me.Height = MdiPrincipal.ScaleHeight
  subAjustaTelaGeral Me
  
  If (XGT_NomeAplic = "QUALIFIN") Then
    
  End If
  
  subManutencaoJanelasAtivas "I", "TelaNotasFiscais"
  'Associa um banco de dados à tabela Notas Fiscais
  subCarregaDadosNV Adodc1, "", "nofi_dt_entrada", _
                         "", "SELECT * FROM ConsFINNotasFiscais WHERE nofi_tx_tipomov='" & EntSaida & "'" & _
                         " AND empr_cd_empresa=" & PCodEmpresa & " AND tido_tx_Sigla = 'NFFS' AND nofi_tx_tipofatura <> '3'"
  
  If EntSaida = "E" Then
     TelaNotasFiscais.Caption = "Manutenção e Consulta de Contas a Receber"
     CmdDevGlosa.Caption = "&Glosa"
'     CmdSair.Top = CmdDevGlosa.Top
'     CmdSair.Left = CmdDevGlosa.Left
'     CmdDevGlosa.Visible = False 'Temporário
  End If
  subHabilitaBotoes
  filtra_especial = True
  subTelaValoresGlobais "G"
  PrimeiraVez = True
  If FunTabelaVazia(Adodc1) Then
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdCopiar.Enabled = False
    CmdRecibo.Enabled = False
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
  Else
    If Adodc1.Recordset.EOF Then
        Adodc1.Recordset.MoveLast
    End If
  End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaNotasFiscais"
End Sub

Private Sub subImprimeNF(NrNF As Integer)
  Dim XLO_RSTOTAL As ADODB.Recordset, XLO_MARGEM As ADODB.Recordset
  Dim XLT_APRESENTAISS As String
  
  On Error GoTo erro

  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  
  'Nota Fiscal
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
    "nofi_cd_notafiscal = '" & Adodc1.Recordset("nofi_cd_notafiscal").Value & "'"
  XGT_CONJUNCAO = " AND "
  
  'Filtra a empresa Ativa
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)
  
  'Abre os recordsets e verifica se eles possuem dados
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFATNFServico WHERE " & XGT_SELECAO)
  Set XLO_RSTOTAL = ConexaoRelatorio.Execute( _
    "SELECT sum(itnf_vl_valor * itnf_nr_qtditens) AS Liquido " & _
    "FROM ConsFATNFServico WHERE " & XGT_SELECAO)
  
  'Carrega os relatórios
    If UCase(PCliente) = "COSTA ANDRADE" Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\" & XLT_TipoPapel)
    ElseIf UCase(PCliente) = "QUALIDADOS" Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\NFServico_" & NrNF & " - Qualidados.rpt")
    Else
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\NFServico_" & NrNF & ".rpt")
    End If
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Vl Liquido
  On Error GoTo Continua
  XGR_RELATORIO.FormulaFields.GetItemByName("VlBruto_Cab").Text = FunTrataFloat(XLO_RSTOTAL("Liquido").Value)

Continua:
  On Error GoTo erro
  
  'Verifica as diferenças entre as tabelas do banco e do relatório e atualiza
  XGR_RELATORIO.Database.Verify
  'Define as margens
  SubQOpenRecordset XLO_MARGEM, _
    "SELECT * FROM FormulariosMargens WHERE foma_tx_formulario = 'Nota Fiscal'", _
    Estatico
  
  
  If UCase(PCliente) = "QUALIDADOS" Then
    XGR_RELATORIO.TopMargin = 150 * XLO_MARGEM("foma_nr_superior").Value
    XGR_RELATORIO.BottomMargin = 1200 * XLO_MARGEM("foma_nr_inferior").Value
    XGR_RELATORIO.LeftMargin = 130 * XLO_MARGEM("foma_nr_esquerda").Value
    XGR_RELATORIO.RightMargin = 567 * XLO_MARGEM("foma_nr_direita").Value
  Else
    XGR_RELATORIO.TopMargin = 567 * XLO_MARGEM("foma_nr_superior").Value
    XGR_RELATORIO.BottomMargin = 567 * XLO_MARGEM("foma_nr_inferior").Value
    XGR_RELATORIO.LeftMargin = 567 * XLO_MARGEM("foma_nr_esquerda").Value
    XGR_RELATORIO.RightMargin = 567 * XLO_MARGEM("foma_nr_direita").Value
  End If
  
  If MsgBox("Imprime valor referente a ISS?", vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
    XLT_APRESENTAISS = "S"
  Else
    XLT_APRESENTAISS = "N"
  End If
  
  With XGR_RELATORIO.FormulaFields
      .GetItemByName("ApresentaISS").Text = Chr(34) & XLT_APRESENTAISS & Chr(34)
  End With
  'Coloca o relatório no componente para visualização
  FrmVisRelatorios.CrvRelatorio.ReportSource = XGR_RELATORIO
  FrmVisRelatorios.CrvRelatorio.ViewReport
  FrmVisRelatorios.Show
  
  Me.MousePointer = vbDefault
  Exit Sub
    
erro:
  MsgBox Err.Number & " - " & Err.Description, vbCritical, "Erro"
  Me.MousePointer = vbDefault
End Sub

Private Sub TDBGrid1_SelChange(Cancel As Integer)

'Rotina para somar um conjunto de campos selecionados de uma coluna

Dim XLD_TOTALSELECAO As Variant
    Dim i As Integer

    i = 0
    
    XLD_TOTALSELECAO = 0
       
    If TDBGrid1.SelRange Then
        If TDBGrid1.SelStartCol = TDBGrid1.SelEndCol And (TDBGrid1.SelEndCol = 5) Then
        
            For i = 0 To TDBGrid1.SelBookmarks.Count - 1 Step 1
            
                If (TDBGrid1.Columns(TDBGrid1.SelEndCol).CellValue(TDBGrid1.SelBookmarks(i))) <> "" Then
                    XLD_TOTALSELECAO = XLD_TOTALSELECAO + (TDBGrid1.Columns(TDBGrid1.SelEndCol).CellValue(TDBGrid1.SelBookmarks(i)))
                End If
            Next
            
            MsgBox "Total selecionado: R$ " & Format(CStr(XLD_TOTALSELECAO), "standard"), vbInformation, "Seleção"
        End If
        
        
    End If

End Sub
