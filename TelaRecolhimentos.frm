VERSION 5.00
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "TDBG7.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form TelaRecolhimentos 
   Caption         =   "Recolhimentos"
   ClientHeight    =   4545
   ClientLeft      =   90
   ClientTop       =   1350
   ClientWidth     =   8910
   Icon            =   "TelaRecolhimentos.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   4545
   ScaleWidth      =   8910
   WindowState     =   2  'Maximized
   Begin Threed.SSPanel PanRecolhimento 
      Height          =   2265
      Left            =   120
      TabIndex        =   10
      Top             =   1290
      Visible         =   0   'False
      Width           =   8745
      _Version        =   65536
      _ExtentX        =   15425
      _ExtentY        =   3995
      _StockProps     =   15
      Caption         =   "Recolhimento"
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
      BevelInner      =   1
      Alignment       =   0
      Enabled         =   0   'False
      Begin VB.CommandButton CmdConfirmar 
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
         Left            =   6210
         TabIndex        =   14
         Top             =   1785
         Width           =   1140
      End
      Begin VB.CommandButton CmdSairEntMult 
         BackColor       =   &H00000000&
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
         Left            =   7455
         TabIndex        =   15
         Top             =   1785
         Width           =   1140
      End
      Begin VB.ComboBox CboTipoPagto 
         Height          =   315
         ItemData        =   "TelaRecolhimentos.frx":0442
         Left            =   6570
         List            =   "TelaRecolhimentos.frx":045B
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   540
         Width           =   2070
      End
      Begin MSAdodcLib.Adodc DatConta 
         Height          =   330
         Left            =   -1965
         Top             =   2490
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
         Left            =   -120
         Top             =   1635
         Visible         =   0   'False
         Width           =   1935
         _ExtentX        =   3413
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
      Begin MSDataListLib.DataCombo CboPlanoContas 
         Bindings        =   "TelaRecolhimentos.frx":04B5
         Height          =   330
         Left            =   1740
         TabIndex        =   13
         Top             =   1365
         Width           =   6870
         _ExtentX        =   12118
         _ExtentY        =   582
         _Version        =   393216
         Enabled         =   0   'False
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
      Begin MSDataListLib.DataCombo cboCCorrente 
         Bindings        =   "TelaRecolhimentos.frx":04CC
         Height          =   315
         Left            =   1740
         TabIndex        =   12
         Top             =   945
         Width           =   6885
         _ExtentX        =   12144
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "coco_cd_codigo"
         Text            =   ""
      End
      Begin MSComCtl2.DTPicker DtpRecolhimento 
         Height          =   315
         Left            =   3180
         TabIndex        =   9
         Top             =   525
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         DateIsNull      =   -1  'True
         Format          =   24576001
         CurrentDate     =   37455
      End
      Begin MSDataListLib.DataCombo CboIdentificador 
         Bindings        =   "TelaRecolhimentos.frx":04EB
         Height          =   315
         Left            =   1740
         TabIndex        =   26
         Top             =   1800
         Width           =   3075
         _ExtentX        =   5424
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
         Left            =   4815
         TabIndex        =   27
         Top             =   1800
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "TelaRecolhimentos.frx":050A
         Picture         =   "TelaRecolhimentos.frx":095C
      End
      Begin MSAdodcLib.Adodc DatIdentificador 
         Height          =   330
         Left            =   0
         Top             =   0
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
         Left            =   555
         TabIndex        =   28
         Top             =   1845
         Width           =   1155
      End
      Begin VB.Label LblRecolhimento 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "Recolhimento:"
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
         Height          =   225
         Left            =   1770
         TabIndex        =   23
         Top             =   570
         Width           =   1365
      End
      Begin VB.Label LblCCorrente 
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
         Left            =   330
         TabIndex        =   22
         Top             =   960
         Width           =   1365
      End
      Begin VB.Label LblTipoPagto 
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
         Height          =   240
         Left            =   4980
         TabIndex        =   21
         Top             =   570
         Width           =   1530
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
         Left            =   345
         TabIndex        =   20
         Top             =   1395
         Width           =   1350
      End
   End
   Begin Threed.SSPanel PnlDados 
      Height          =   945
      Left            =   120
      TabIndex        =   17
      Top             =   75
      Width           =   8745
      _Version        =   65536
      _ExtentX        =   15425
      _ExtentY        =   1667
      _StockProps     =   15
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.Frame FraTipo 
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
         Left            =   4095
         TabIndex        =   1
         Top             =   135
         Width           =   3555
         Begin VB.OptionButton OptAmbos 
            Caption         =   "Ambos"
            Height          =   200
            Left            =   2685
            TabIndex        =   4
            Top             =   240
            Width           =   825
         End
         Begin VB.OptionButton OptRecolhido 
            Caption         =   "Recolhido"
            Height          =   200
            Left            =   45
            TabIndex        =   2
            Top             =   240
            Width           =   1095
         End
         Begin VB.OptionButton OptNaoRecolhido 
            Caption         =   "Não Recolhido"
            Height          =   200
            Left            =   1185
            TabIndex        =   3
            Top             =   240
            Value           =   -1  'True
            Width           =   1455
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Período"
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
         Left            =   135
         TabIndex        =   0
         Top             =   135
         Width           =   3930
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   315
            Left            =   645
            TabIndex        =   24
            Top             =   225
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   24576001
            CurrentDate     =   37455
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   315
            Left            =   2505
            TabIndex        =   25
            Top             =   225
            Width           =   1350
            _ExtentX        =   2381
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   24576001
            CurrentDate     =   37455
         End
         Begin VB.Label Lblinicio 
            Alignment       =   2  'Center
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
            Height          =   255
            Left            =   30
            TabIndex        =   19
            Top             =   255
            Width           =   660
         End
         Begin VB.Label lblfim 
            Alignment       =   2  'Center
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
            Height          =   255
            Left            =   2100
            TabIndex        =   18
            Top             =   255
            Width           =   375
         End
      End
      Begin Threed.SSCommand CmdPesquisar 
         Height          =   330
         Left            =   7710
         TabIndex        =   5
         Top             =   405
         Width           =   945
         _Version        =   65536
         _ExtentX        =   1667
         _ExtentY        =   582
         _StockProps     =   78
         Caption         =   "&Pesquisar"
      End
   End
   Begin TrueDBGrid70.TDBGrid TDBGrid1 
      Height          =   2985
      Left            =   120
      TabIndex        =   6
      Top             =   1080
      Width           =   8745
      _ExtentX        =   15425
      _ExtentY        =   5265
      _LayoutType     =   4
      _RowHeight      =   31
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Previsão"
      Columns(0).DataField=   ""
      Columns(0).NumberFormat=   "dd/mm/yy"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Código Atividade"
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Fornecedor"
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Tipo Documento"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Valor Retido"
      Columns(4).DataField=   ""
      Columns(4).NumberFormat=   "Standard"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   80
      Columns(5)._MaxComboItems=   5
      Columns(5).ValueItems(0)._DefaultItem=   0
      Columns(5).ValueItems(0).Value=   "N"
      Columns(5).ValueItems(0).Value.vt=   8
      Columns(5).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(5).ValueItems(0).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
      Columns(5).ValueItems(0).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
      Columns(5).ValueItems(0).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
      Columns(5).ValueItems(0).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
      Columns(5).ValueItems(0).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
      Columns(5).ValueItems(0).DisplayValue(5)=   "AP///////////4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////////wAA"
      Columns(5).ValueItems(0).DisplayValue(6)=   "////////////gICA////////////////////////////////////gICA////////////////AAD/"
      Columns(5).ValueItems(0).DisplayValue(7)=   "//////////+AgID///////////////////////////////////+AgID///////////////8AAP//"
      Columns(5).ValueItems(0).DisplayValue(8)=   "/////////4CAgP///////////////////////////////////4CAgP///////////////wAA////"
      Columns(5).ValueItems(0).DisplayValue(9)=   "////////gICA////////////////////////////////////gICA////////////////AAD/////"
      Columns(5).ValueItems(0).DisplayValue(10)=   "//////+AgID///////////////////////////////////+AgID///////////////8AAP//////"
      Columns(5).ValueItems(0).DisplayValue(11)=   "/////4CAgP///////////////////////////////////4CAgP///////////////wAA////////"
      Columns(5).ValueItems(0).DisplayValue(12)=   "////gICA////////////////////////////////////gICA////////////////AAD/////////"
      Columns(5).ValueItems(0).DisplayValue(13)=   "//+AgID///////////////////////////////////+AgID///////////////8AAP//////////"
      Columns(5).ValueItems(0).DisplayValue(14)=   "/4CAgP///////////////////////////////////4CAgP///////////////wAA////////////"
      Columns(5).ValueItems(0).DisplayValue(15)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICA////////////////AAD/////////////"
      Columns(5).ValueItems(0).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
      Columns(5).ValueItems(0).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
      Columns(5).ValueItems(0).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
      Columns(5).ValueItems(0).DisplayValue.vt=   9
      Columns(5).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(1)._DefaultItem=   0
      Columns(5).ValueItems(1).Value=   "S"
      Columns(5).ValueItems(1).Value.vt=   8
      Columns(5).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(5).ValueItems(1).DisplayValue(0)=   "bHQAABIEAABCTRIEAAAAAAAANgAAACgAAAARAAAAEwAAAAEAGAAAAAAA3AMAAAAAAAAAAAAAAAAA"
      Columns(5).ValueItems(1).DisplayValue(1)=   "AAAAAAD///////////////////////////////////////////////////////////////////8A"
      Columns(5).ValueItems(1).DisplayValue(2)=   "////////////////////////////////////////////////////////////////////AP//////"
      Columns(5).ValueItems(1).DisplayValue(3)=   "/////////////////////////////////////////////////////////////wD/////////////"
      Columns(5).ValueItems(1).DisplayValue(4)=   "//////////////////////////////////////////////////////8A////////////gICAgICA"
      Columns(5).ValueItems(1).DisplayValue(5)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICA////////////AP///////////4CAgP//////////"
      Columns(5).ValueItems(1).DisplayValue(6)=   "/////////////////////////4CAgP///////////wD///////////+AgID///////////8AAAD/"
      Columns(5).ValueItems(1).DisplayValue(7)=   "//////////////////+AgID///////////8A////////////gICA////////AAAAAAAAAAAA////"
      Columns(5).ValueItems(1).DisplayValue(8)=   "////////////gICA////////////AP///////////4CAgP///wAAAAAAAAAAAAAAAAAAAP//////"
      Columns(5).ValueItems(1).DisplayValue(9)=   "/////4CAgP///////////wD///////////+AgID///8AAAAAAAD///8AAAAAAAAAAAD///////+A"
      Columns(5).ValueItems(1).DisplayValue(10)=   "gID///////////8A////////////gICA////AAAA////////////AAAAAAAAAAAA////gICA////"
      Columns(5).ValueItems(1).DisplayValue(11)=   "////////AP///////////4CAgP///////////////////////wAAAAAAAP///4CAgP//////////"
      Columns(5).ValueItems(1).DisplayValue(12)=   "/wD///////////+AgID///////////////////////////8AAAD///+AgID///////////8A////"
      Columns(5).ValueItems(1).DisplayValue(13)=   "////////gICA////////////////////////////////////gICA////////////AP//////////"
      Columns(5).ValueItems(1).DisplayValue(14)=   "/4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////wD/////////////////"
      Columns(5).ValueItems(1).DisplayValue(15)=   "//////////////////////////////////////////////////8A////////////////////////"
      Columns(5).ValueItems(1).DisplayValue(16)=   "////////////////////////////////////////////AP//////////////////////////////"
      Columns(5).ValueItems(1).DisplayValue(17)=   "/////////////////////////////////////wD/////////////////////////////////////"
      Columns(5).ValueItems(1).DisplayValue(18)=   "//////////////////////////////8A"
      Columns(5).ValueItems(1).DisplayValue.vt=   9
      Columns(5).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems.Count=   2
      Columns(5).Caption=   "Selecionar"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "CodigoDesc"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Recolhimento"
      Columns(7).DataField=   ""
      Columns(7).NumberFormat=   "dd/mm/yy"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "Documento"
      Columns(8).DataField=   ""
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Histórico"
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   10
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0).AllowColMove=   -1  'True
      Splits(0).FetchRowStyle=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=10"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1455"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1376"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=1049105"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(8)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(9)=   "Column(0)._MinWidth=6235258"
      Splits(0)._ColumnProps(10)=   "Column(1).Width=1561"
      Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=1482"
      Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=1049104"
      Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(16)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(18)=   "Column(1)._MinWidth=63056624"
      Splits(0)._ColumnProps(19)=   "Column(2).Width=3519"
      Splits(0)._ColumnProps(20)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._WidthInPix=3440"
      Splits(0)._ColumnProps(22)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=1049104"
      Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(25)=   "Column(2).AllowFocus=0"
      Splits(0)._ColumnProps(26)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(27)=   "Column(2)._MinWidth=61867596"
      Splits(0)._ColumnProps(28)=   "Column(3).Width=1905"
      Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=1826"
      Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(32)=   "Column(3)._ColStyle=1049104"
      Splits(0)._ColumnProps(33)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(34)=   "Column(3).AllowFocus=0"
      Splits(0)._ColumnProps(35)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(36)=   "Column(4).Width=1667"
      Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=1588"
      Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=1049362"
      Splits(0)._ColumnProps(41)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(42)=   "Column(4).AllowFocus=0"
      Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(44)=   "Column(5).Width=1746"
      Splits(0)._ColumnProps(45)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(5)._WidthInPix=1667"
      Splits(0)._ColumnProps(47)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(5)._ColStyle=1049105"
      Splits(0)._ColumnProps(49)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(50)=   "Column(5).AllowFocus=0"
      Splits(0)._ColumnProps(51)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(52)=   "Column(6).Width=265"
      Splits(0)._ColumnProps(53)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(54)=   "Column(6)._WidthInPix=185"
      Splits(0)._ColumnProps(55)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(56)=   "Column(6).AllowSizing=0"
      Splits(0)._ColumnProps(57)=   "Column(6)._ColStyle=1048849"
      Splits(0)._ColumnProps(58)=   "Column(6).Visible=0"
      Splits(0)._ColumnProps(59)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(60)=   "Column(6).AllowFocus=0"
      Splits(0)._ColumnProps(61)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(62)=   "Column(7).Width=2223"
      Splits(0)._ColumnProps(63)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(64)=   "Column(7)._WidthInPix=2143"
      Splits(0)._ColumnProps(65)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(66)=   "Column(7)._ColStyle=1048848"
      Splits(0)._ColumnProps(67)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(68)=   "Column(7).AllowFocus=0"
      Splits(0)._ColumnProps(69)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(70)=   "Column(8).Width=1852"
      Splits(0)._ColumnProps(71)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(72)=   "Column(8)._WidthInPix=1773"
      Splits(0)._ColumnProps(73)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(74)=   "Column(8)._ColStyle=1049104"
      Splits(0)._ColumnProps(75)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(76)=   "Column(8).AllowFocus=0"
      Splits(0)._ColumnProps(77)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(78)=   "Column(8)._MinWidth=64"
      Splits(0)._ColumnProps(79)=   "Column(9).Width=3678"
      Splits(0)._ColumnProps(80)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(81)=   "Column(9)._WidthInPix=3598"
      Splits(0)._ColumnProps(82)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(83)=   "Column(9)._ColStyle=1048848"
      Splits(0)._ColumnProps(84)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(85)=   "Column(9).AllowFocus=0"
      Splits(0)._ColumnProps(86)=   "Column(9).Order=10"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DataMode        =   4
      DefColWidth     =   1,134
      HeadLines       =   2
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
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=60,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(9)   =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=35"
      _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(18)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(19)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(20)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=45,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=47,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=43,.alignment=2,.valignment=2"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=44,.alignment=2"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=45"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=47"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=32,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=44,.alignment=2"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=45"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=47"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=58,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=44,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=45"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=47"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=62,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=59,.parent=44,.alignment=2"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=60,.parent=45"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=61,.parent=47"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=66,.parent=43,.alignment=1,.valignment=2"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=63,.parent=44,.alignment=1"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=64,.parent=45"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=65,.parent=47"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=70,.parent=43,.alignment=2,.valignment=2"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=67,.parent=44,.alignment=2"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=68,.parent=45"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=69,.parent=47"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=74,.parent=43,.alignment=2,.valignment=2"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=71,.parent=44"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=72,.parent=45"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=73,.parent=47"
      _StyleDefs(60)  =   "Splits(0).Columns(7).Style:id=78,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(61)  =   "Splits(0).Columns(7).HeadingStyle:id=75,.parent=44,.alignment=0"
      _StyleDefs(62)  =   "Splits(0).Columns(7).FooterStyle:id=76,.parent=45"
      _StyleDefs(63)  =   "Splits(0).Columns(7).EditorStyle:id=77,.parent=47"
      _StyleDefs(64)  =   "Splits(0).Columns(8).Style:id=82,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(65)  =   "Splits(0).Columns(8).HeadingStyle:id=79,.parent=44,.alignment=2"
      _StyleDefs(66)  =   "Splits(0).Columns(8).FooterStyle:id=80,.parent=45"
      _StyleDefs(67)  =   "Splits(0).Columns(8).EditorStyle:id=81,.parent=47"
      _StyleDefs(68)  =   "Splits(0).Columns(9).Style:id=86,.parent=43,.alignment=0,.valignment=2"
      _StyleDefs(69)  =   "Splits(0).Columns(9).HeadingStyle:id=83,.parent=44,.alignment=0"
      _StyleDefs(70)  =   "Splits(0).Columns(9).FooterStyle:id=84,.parent=45"
      _StyleDefs(71)  =   "Splits(0).Columns(9).EditorStyle:id=85,.parent=47"
      _StyleDefs(72)  =   "Named:id=33:Normal"
      _StyleDefs(73)  =   ":id=33,.parent=0"
      _StyleDefs(74)  =   "Named:id=34:Heading"
      _StyleDefs(75)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(76)  =   ":id=34,.wraptext=-1"
      _StyleDefs(77)  =   "Named:id=35:Footing"
      _StyleDefs(78)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(79)  =   "Named:id=36:Selected"
      _StyleDefs(80)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(81)  =   "Named:id=37:Caption"
      _StyleDefs(82)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(83)  =   "Named:id=38:HighlightRow"
      _StyleDefs(84)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(85)  =   "Named:id=39:EvenRow"
      _StyleDefs(86)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(87)  =   "Named:id=40:OddRow"
      _StyleDefs(88)  =   ":id=40,.parent=33"
      _StyleDefs(89)  =   "Named:id=41:RecordSelector"
      _StyleDefs(90)  =   ":id=41,.parent=34"
      _StyleDefs(91)  =   "Named:id=42:FilterBar"
      _StyleDefs(92)  =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   480
      Left            =   120
      TabIndex        =   16
      Top             =   4050
      Width           =   8790
      _Version        =   65536
      _ExtentX        =   15505
      _ExtentY        =   847
      _StockProps     =   15
      BackColor       =   12632256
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
      Begin VB.CommandButton CmdRecolhimento 
         Caption         =   "&Recolhimento"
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
         Left            =   2520
         TabIndex        =   7
         Top             =   120
         Width           =   1500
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
         Left            =   4800
         TabIndex        =   8
         Top             =   120
         Width           =   1500
      End
   End
End
Attribute VB_Name = "TelaRecolhimentos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim Vetor1 As New XArray
Dim ResForm As Object
Dim TipoCh As String 'Indica o tipo de impressão do cheque
                     'U:somente um cheque será impresso
                     'S:somente os cheques selecionados serão impressos
                     'C:será impresso um cheque consolidado
Dim XCCorrente As Integer 'Armazena o cod. da Conta Corrente padrao da empresa
Dim CarregouGrid As Boolean 'Indica se o grid já foi carregado ou não
Dim XConta As Integer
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


Function funChecarDARF() As Boolean
    Dim CodAtividade As String
    
    funChecarDARF = True
    
    If Vetor1(0, 0) <> Empty Then
        TDBGrid1.MoveFirst
        While Not (TDBGrid1.EOF) And TDBGrid1.Columns("Selecionar").Value = "N" Or IsDate(TDBGrid1.Columns("recolhimento").Value)
            TDBGrid1.MoveNext
        Wend
        If TDBGrid1.EOF Then
            MsgBox "Não existem recolhimentos selecionados.", vbCritical, "ATENÇÃO"
            PanRecolhimento.Visible = False
            Exit Function
        Else
            CodAtividade = TDBGrid1.Columns("Código Atividade")
        End If
        
        TDBGrid1.MoveFirst
        Do While Not TDBGrid1.EOF
            If TDBGrid1.Columns("Selecionar").Value = "S" Then
               If CodAtividade <> TDBGrid1.Columns("Código Atividade") And Not IsDate(TDBGrid1.Columns("recolhimento").Value) Then
                   MsgBox "Os recolhimentos selecionados devem possuir o mesmo código de atividade.", vbCritical, "ATENÇÃO"
                   Exit Function
               End If
            End If
            TDBGrid1.MoveNext
        Loop
                
        If FunObrigatorioCBO(CboCCorrente, "O preenchimento do campo Conta Corrente é obrigatório.") Then Exit Function
       ' If FunObrigatorioMSK(MskPcr, "O preenchimento do campo Centro Custo é obrigatório.") Then Exit Function
        If FunObrigatorioCBOX(CboTipoPagto, "O preenchimento do campo Tipo de Pagamento é obrigatório.") Then Exit Function
        
    End If
    
    funChecarDARF = False
End Function

Sub subAjustarTela()
    Formulario.Top = 0
    Formulario.Height = Resolucaoy - 1380
    Formulario.Width = ResolucaoX - 60
    Formulario.Left = 5
    Formulario.PnlDados.Top = 45 '*
    Formulario.PnlDados.Left = 75 '*
    Formulario.TDBGrid1.Top = Formulario.PnlDados.Top + Formulario.PnlDados.Height + 45
    Formulario.TDBGrid1.Left = 75
    Formulario.TDBGrid1.Width = Formulario.Width - 300
    Formulario.TDBGrid1.Height = Formulario.Height - Formulario.TDBGrid1.Top - Formulario.PanBotoes.Height - 450
    Formulario.PanBotoes.Top = Formulario.TDBGrid1.Top + Formulario.TDBGrid1.Height + 50
    Formulario.PanBotoes.Left = 75 + (Formulario.TDBGrid1.Width - Formulario.PanBotoes.Width) / 2
    'Formulario.PnlDados.Left = 75 + (Formulario.TDBGrid1.Width - Formulario.PnlDados.Width) / 2
    Formulario.PnlDados.Width = Formulario.Width - 300
End Sub



Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        'FRM_ContFil = ContFil
        'FRM_Ordem = Ordem
        FRM_Campos_Obrig = Campos_Obrig
        FRM_TipoVar = TipoVar
        'FRM_FiltroOrig = FiltroOrig
        'FRM_FiltroAtual = FiltroAtual
        'FRM_filtra_especial = filtra_especial
        'FRM_Tem_Filtro = Tem_Filtro
        'FRM_ConTelaOrdem = ConTelaOrdem
        FRM_Quantid = Quantid
        'FRM_Filtrou = Filtrou
        FRM_BarraFerramentasPressionada = BarraFerramentasPressionada
        FRM_VariasVezes = VariasVezes
        FRM_XInserir = XInserir
        FRM_XOrigem = XOrigem
        FRM_SQLAtivo = SQLAtivo
        
        'ReDim FRM_Filtros(UBound(Filtros, 1), UBound(Filtros, 2))
        'ReDim FRM_Ordens(UBound(Ordens, 1)) As Integer
        
        'For Count = LBound(Filtros, 1) To UBound(Filtros, 1)
        '    For Count2 = LBound(Filtros, 2) To UBound(Filtros, 2)
        '        FRM_Filtros(Count, Count2) = Filtros(Count, Count2)
        '    Next Count2
        'Next Count
        'For Count = LBound(Ordens) To UBound(Ordens)
        '    FRM_Ordens(Count) = Ordens(Count)
        'Next Count
    ElseIf GuardaOUPegaValores = "P" Then  'Regravando os valores relativos a tela atual variáveis de definição da tela
        'ContFil = FRM_ContFil
        'Ordem = FRM_Ordem
        Campos_Obrig = FRM_Campos_Obrig
        TipoVar = FRM_TipoVar
        'FiltroOrig = FRM_FiltroOrig
        'FiltroAtual = FRM_FiltroAtual
        'filtra_especial = FRM_filtra_especial
        'Tem_Filtro = FRM_Tem_Filtro
        'ConTelaOrdem = FRM_ConTelaOrdem
        Quantid = FRM_Quantid
        'Filtrou = FRM_Filtrou
        BarraFerramentasPressionada = FRM_BarraFerramentasPressionada
        VariasVezes = FRM_VariasVezes
        XInserir = FRM_XInserir
        XOrigem = FRM_XOrigem
        SQLAtivo = FRM_SQLAtivo

        'ReDim Filtros(UBound(FRM_Filtros, 1), UBound(FRM_Filtros, 2))
        'ReDim Ordens(UBound(FRM_Ordens, 1))
        
        'For Count = LBound(FRM_Filtros, 1) To UBound(FRM_Filtros, 1)
        '    For Count2 = LBound(FRM_Filtros, 2) To UBound(FRM_Filtros, 2)
        '        Filtros(Count, Count2) = FRM_Filtros(Count, Count2)
        '    Next Count2
        'Next Count
        'For Count = LBound(FRM_Ordens) To UBound(FRM_Ordens)
        '    Ordens(Count) = FRM_Ordens(Count)
        'Next Count
    End If
End Sub





Private Sub CboCCorrente_Change()
    If CboCCorrente.Text <> "" Then
        DatContaCorrente.Recordset.Bookmark = CboCCorrente.SelectedItem
    End If
End Sub






Private Sub CmdConfirmar_Click()
    Dim XData As String
    Dim XNumDoc As String
    Dim Xvalor As Double
    Dim xsigla As String
    Dim XTipoDoc As Integer, xNumFat As Integer
    Dim ResDoc As Object
    Dim ResFormulario As Object
    
    On Error GoTo TrataErro
    
    If funChecarDARF Then Exit Sub
    
    If Vetor1(0, 0) <> Empty Then
        If TipoRecolhi = "1" Then 'ISS
            xsigla = "DAM"
        ElseIf TipoRecolhi = "2" Then 'IRRF
            xsigla = "DARF"
        ElseIf TipoRecolhi = "3" Then 'INSS
            xsigla = "INSS"
        End If
    
        'Obter o código do tipo de documento p/ DARF/DAM/INSS.
        SubQOpenRecordset ResDoc, "SELECT tido_cd_tipodoc FROM TipoDocumentos WHERE tido_tx_sigla= '" & xsigla & "'", "Estatico"
        XTipoDoc = ResDoc!tido_cd_tipodoc
        ResDoc.Close
    
        XNumDoc = Format(FunPegaGuardaUltimo("D"), "A000000000")
        xNumFat = FunPegaGuardaUltimo("F")
        '**** Atualizando a tabela de descontosNF ****
        TDBGrid1.MoveFirst
        Do While Not TDBGrid1.EOF
            'If TDBGrid1.Columns("Selecionar").Value = "S" Then
            If TDBGrid1.Columns("Selecionar").Value = "S" And Not IsDate(TDBGrid1.Columns("recolhimento").Value) Then
                Sql = "UPDATE DescontosNF " & _
                      "SET deen_nr_darfdam = '" & Right(XNumDoc, 7) & "'," & _
                      "deen_dt_recolhimento = " & FunNuloData(DtpRecolhimento.Value, NomeSgbd) & "" & _
                      "WHERE deen_cd_desconto = " & TDBGrid1.Columns("CodigoDesc")
                Conexao.Execute Sql
                Xvalor = Xvalor + TDBGrid1.Columns("Valor Retido")
                TDBGrid1.Columns("Recolhimento").Value = Format$(DtpRecolhimento.Value, "DD/MM/YY")
                        
                SubQOpenRecordset ResFormulario, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
        
            End If
            TDBGrid1.MoveNext
        Loop
        
        '**** Notas Fiscais/Distribuição/Duplicatas****
        SubQOpenRecordset ResFormulario, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
        ResFormulario.AddNew
        
        ResFormulario!nofi_tx_tipomov = "S"
        ResFormulario!nofi_tx_status = "C"
        ResFormulario!nofi_nr_documento = XNumDoc
        ResFormulario!nofi_tx_serie = "U"
        ResFormulario!tido_cd_tipodoc = XTipoDoc
        ResFormulario!nofi_dt_entrada = Format$(Now, "DD/MM/YY")
        ResFormulario!nofi_dt_emissao = Format$(Now, "DD/MM/YY")
        If TipoRecolhi = "1" Then
            ResFormulario!nofi_tx_historico = "Pago ISS, Cod. Atividade: " + TDBGrid1.Columns("Código Atividade") + ", DAM: " + Right(XNumDoc, 7)
        ElseIf TipoRecolhi = "2" Then
            ResFormulario!nofi_tx_historico = "Pago IRRF, Cod. Atividade: " + TDBGrid1.Columns("Código Atividade") + ", DARF: " + Right(XNumDoc, 7)
        Else
            ResFormulario!nofi_tx_historico = "Pago INSS, Cod. Atividade: " + TDBGrid1.Columns("Código Atividade") + ", GPS: " + Right(XNumDoc, 7)
        End If
        ResFormulario!nofi_vl_valor = Xvalor
        ResFormulario!nofi_tx_distribuir = "N"
        ResFormulario!nofi_nr_fatura = xNumFat
        ResFormulario!nofi_tx_tipofatura = "1"
        ResFormulario!empr_cd_empresa = PCodEmpresa
        
        ResFormulario.Update

        Chave = ResFormulario!nofi_cd_notafiscal
            
        ResFormulario.Close
         
        'Grava distribuição
        'DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
        'Sql = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
        '" VALUES ('" & DatPcr.Recordset.Fields("cere_cd_pcr") & "','" & DatConta.Recordset.Fields("plco_cd_conta") & "'," & FunTrataFloat(CStr(Xvalor)) & "," & Chave & ")"
        'Conexao.Execute Sql
        
        TDBGrid1.MoveFirst
        'Do While Not TDBGrid1.EOF
            'If TDBGrid1.Columns("Selecionar").Value = "S" Then
            'If TDBGrid1.Columns("Selecionar").Value = "S" Then 'And Not IsDate(TDBGrid1.Columns("recolhimento").Value) Then
            DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
            If CboIdentificador <> "" Then DatIdentificador.Recordset.Bookmark = CboIdentificador.SelectedItem
                SubQOpenRecordset ResFormulario, "SELECT cere_cd_pcr, sum(ValorDesc) as Valor FROM ConsFINRecolhimento2 WHERE deen_nr_darfdam = '" & Right(XNumDoc, 7) & "' group by cere_cd_pcr", Dinamico
                While Not ResFormulario.EOF
                    Sql = "INSERT INTO Distribuicao(iden_cd_Projeto,cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
                        " VALUES (" & FunNuloBancoVal(CboIdentificador.BoundText) & ",'" & ResFormulario!cere_cd_pcr & "','" & DatConta.Recordset.Fields("plco_cd_conta") & "'," & FunTrataFloat(CStr(ResFormulario!Valor)) & "," & Chave & ")"
                        
                    Conexao.Execute Sql
                    ResFormulario.MoveNext
                Wend
                ResFormulario.Close
            'End If
            TDBGrid1.MoveNext
        'Loop
        
        'Grava Duplicata
        Sql = "INSERT INTO Duplicatas(dupl_nr_duplicata,dupl_dt_vencimento,dupl_vl_valor,dupl_tx_status,dupl_tx_tipopagrec,coco_cd_codigo,dupl_tx_debcred,dupl_nr_fatura)" & _
              " VALUES ('U'," & FunNuloData(DtpRecolhimento.Value, NomeSgbd) & "," & FunTrataFloat(CStr(Xvalor)) & ",'C','" & CStr(CboTipoPagto.ItemData(CboTipoPagto.ListIndex)) & "'," & CboCCorrente.BoundText & ",'D'," & xNumFat & ")"
        Conexao.Execute Sql
    End If
    
    PanRecolhimento.Visible = False
    PanRecolhimento.Enabled = False
    TDBGrid1.Enabled = True
    TDBGrid1.Refresh
    TDBGrid1.SetFocus
    'Unload Me
    Exit Sub
    
ResumoDoErro:
    Unload Me
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Conexao.Rollback
    Resume ResumoDoErro
End Sub

Private Sub CmdLimparIdentif2_Click()
    CboIdentificador.BoundText = 0
    CboIdentificador.Text = ""
End Sub

Private Sub CmdPesquisar_Click()
    Dim Sql As String
'    Dim Sigla As String
'
'    If TipoRecolhi = "1" Then 'ISS
'        Sigla = "DAM"
'    ElseIf TipoRecolhi = "2" Then 'IRRF
'        Sigla = "DARF"
'    ElseIf TipoRecolhi = "3" Then 'INSS
'        Sigla = "INSS"
'    End If
           
    If OptAmbos.Value = True Then
        If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINRecolhimento WHERE empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " ORDER BY deen_dt_prevrecolhimento "
        ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINRecolhimento WHERE empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " ORDER BY deen_dt_prevrecolhimento "
        ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINRecolhimento WHERE empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " ORDER BY deen_dt_prevrecolhimento "
        ElseIf Not IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINRecolhimento WHERE empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento <= " & FunNuloData(Now, NomeSgbd) & " ORDER BY deen_dt_prevrecolhimento "
        End If
        
    ElseIf OptRecolhido.Value = True Then
        If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINRecolhimento WHERE empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " and deen_dt_recolhimento is not null ORDER BY deen_dt_recolhimento"
        ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINRecolhimento WHERE empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and deen_dt_recolhimento is not null ORDER BY deen_dt_recolhimento "
        ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINRecolhimento WHERE empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " and deen_dt_recolhimento is not null ORDER BY deen_dt_recolhimento "
        ElseIf Not IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINRecolhimento WHERE empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento <= " & FunNuloData(Now, NomeSgbd) & " and deen_dt_recolhimento is not null ORDER BY deen_dt_recolhimento "
        End If
        
    ElseIf OptNaoRecolhido.Value = True Then
        If IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINRecolhimento WHERE empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " and deen_dt_recolhimento is null ORDER BY deen_dt_prevrecolhimento"
        ElseIf IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINRecolhimento WHERE empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & " and deen_dt_recolhimento is null ORDER BY deen_dt_prevrecolhimento "
        ElseIf Not IsDate(dtpInicio.Value) And IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINRecolhimento WHERE empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento <= " & FunNuloData(dtpFim.Value, NomeSgbd) & " and deen_dt_recolhimento is null ORDER BY deen_dt_prevrecolhimento "
        ElseIf Not IsDate(dtpInicio.Value) And Not IsDate(dtpFim.Value) Then
            Sql = "SELECT * FROM ConsFINRecolhimento WHERE empr_cd_empresa = " & PCodEmpresa & " and desc_tx_tipobase = '" & TipoRecolhi & "' and deen_dt_prevrecolhimento <= " & FunNuloData(Now, NomeSgbd) & " and deen_dt_recolhimento is null ORDER BY deen_dt_prevrecolhimento "
        End If
        
    End If
    subCarregaVetor Sql, Array("deen_dt_prevrecolhimento", "desc_nr_atividade", "focl_tx_fantasia", "TipoDocDesc", "deen_vl_valor", "Selecionar", "deen_cd_desconto", "deen_dt_recolhimento", "NumDocumento", "historico"), Vetor1, TDBGrid1
    
    If Vetor1(0, 0) = Empty Then
       CmdRecolhimento.Enabled = False
       CmdSair.Enabled = True
    Else
        TDBGrid1.MoveFirst
        Do While Not TDBGrid1.EOF
           If IsDate(TDBGrid1.Columns("Recolhimento")) Then
              TDBGrid1.Columns("Selecionar").Value = "S"
           Else
              TDBGrid1.Columns("Selecionar").Value = "N"
           End If
           TDBGrid1.MoveNext
        Loop
        CmdRecolhimento.Enabled = True
    End If
    
    TDBGrid1.SetFocus
    TDBGrid1.Refresh
    
    filtra_especial = True
        
    If Vetor1(0, 0) <> Empty Then
        TDBGrid1.MoveFirst
    End If
            
'    subTelaValoresGlobais "G"
'    PrimeiraVez = True
    
    CarregouGrid = True

End Sub


Private Sub CmdRecolhimento_Click()
    If Vetor1(0, 0) <> Empty Then
        TDBGrid1.MoveFirst
        While Not (TDBGrid1.EOF) And ((TDBGrid1.Columns("selecionar").Value = "S" And IsDate(TDBGrid1.Columns("recolhimento").Value)) Or TDBGrid1.Columns("selecionar").Value = "N")
            TDBGrid1.MoveNext
        Wend
        If TDBGrid1.EOF Then
            If OptNaoRecolhido.Value = True Then
                MsgBox "Nenhum imposto foi selecionado.", vbCritical, "ATENÇÃO"
            Else
                MsgBox "Todos os Impostos Selecionados já foram recolhidos.", vbCritical, "ATENÇÃO"
            End If
            PanRecolhimento.Visible = False
            TDBGrid1.MoveFirst
            Exit Sub
        End If
    End If
    PanRecolhimento.Visible = True
    PanRecolhimento.Enabled = True
    PanRecolhimento.Top = (TDBGrid1.Height - PanRecolhimento.Height) / 2
    PanRecolhimento.Left = (TDBGrid1.Width - PanRecolhimento.Width) / 2
    DtpRecolhimento.Value = Format(Now, "dd/mm/yy")
    DtpRecolhimento.SetFocus
    CboCCorrente.BoundText = XCCorrente
    CboTipoPagto.ListIndex = 0
'    MskPcr.Mask = ""
 '   MskPcr.Text = ""
  '  MskPcr.Mask = pPCRmascara
   ' CboPcr.Text = ""
End Sub

Private Sub CmdSair_Click()
    
    Unload Me

End Sub

Private Sub CmdSairEntMult_Click()
    PanBotoes.Enabled = True
    PanRecolhimento.Visible = False
    PanRecolhimento.Enabled = False
    CmdRecolhimento.Enabled = True
    TDBGrid1.Enabled = True
    TDBGrid1.SetFocus
End Sub







Private Sub TDBGrid1_AfterColUpdate(ByVal ColIndex As Integer)
'    If ColIndex = 5 Then
'
'        If TDBGrid1.Columns(5).Value = "S" Then
'            TDBGrid1.Columns(5).Value = "N"
'        Else
'            TDBGrid1.Columns(5).Value = "S"
'        End If
'    End If
End Sub

Private Sub TDBGrid1_DblClick()
    If Not TDBGrid1.EOF And Not TDBGrid1.BOF Then
        If IsDate(TDBGrid1.Columns("recolhimento").Value) Then
            MsgBox "Este Imposto já foi recolhido!", vbCritical, "ATENÇÃO"
            Exit Sub
        End If
        
        If Not TDBGrid1.EOF And Not TDBGrid1.BOF Then
              If TDBGrid1.Columns("Selecionar").Value = "N" Then
                 TDBGrid1.Columns("Selecionar").Value = "S"
              Else
                 TDBGrid1.Columns("Selecionar").Value = "N"
              End If
              TDBGrid1.Refresh
        End If
    End If
End Sub

Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueDBGrid70.StyleDisp)
    If IsDate(TDBGrid1.Columns("Recolhimento").CellText(Bookmark)) Then
        RowStyle.ForeColor = &HFF&
    End If
End Sub


Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = 2 Then   'Verifica se o botão da direita foi pressionado
        MsgBox "Esta tela não pode ser filtrada."
'        Set Formulario = TelaCheques
'        subTelaValoresGlobais "P"
'        funExecutaFiltro Adodc1, TDBGrid1, X
'        subTelaValoresGlobais "G"
    End If
    
    CmdRecolhimento.Enabled = True

End Sub


Private Sub Form_Activate()
    Set Formulario = TelaRecolhimentos
    
    'Call subAjustarTela

    If CarregouGrid Then
        If Not PrimeiraVez Then
            subTelaValoresGlobais "P"
        End If
        PrimeiraVez = False
    End If
    dtpInicio.SetFocus
    CboTipoPagto.RemoveItem (1)
    CboTipoPagto.RemoveItem (1)
    'CboTipoPagto.RemoveItem (1)
    CboTipoPagto.RemoveItem (3)
End Sub

Private Sub Form_Load()
    Dim ResPadrao As Object
    
    Set Formulario = TelaRecolhimentos
    
    Call subAjustarTela
    
    subManutencaoJanelasAtivas "I", "TelaRecolhimentos"
    subConectarControleDadosNV DatContaCorrente, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    'subConectarControleDados DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' and (plco_tx_recdesp= 'D' or plco_tx_recdesp= 'G') ORDER BY plco_tx_desccontabil", Estatico
    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_tx_desccontabil", Estatico
'    subConectarControleDados DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
    subConectarControleDadosNV DatIdentificador, "SELECT * FROM Identificadores ORDER BY iden_tx_descricao", Estatico

    SubQOpenRecordset ResPadrao, "SELECT Empr_cd_codcontacorrente FROM Empresas", "Estatico"
    If Not IsNull(ResPadrao!Empr_cd_codcontacorrente) Then XCCorrente = ResPadrao!Empr_cd_codcontacorrente
    ResPadrao.Close
    
    SubQOpenRecordset ResPadrao, "SELECT plco_cd_CodReduzido FROM ConsFINPlcDescImp WHERE desc_tx_tipobase ='" & TipoRecolhi & "'", "Estatico"
    While Not ResPadrao.EOF And IsNull(ResPadrao!plco_cd_codreduzido)
        ResPadrao.MoveNext
    Wend
    If Not ResPadrao.EOF And Not IsNull(ResPadrao!plco_cd_codreduzido) Then
        CboPlanoContas.BoundText = ResPadrao!plco_cd_codreduzido
    End If
    ResPadrao.Close
    
'    MskPcr.Mask = pPCRmascara
    
    If TipoRecolhi = "1" Then
        TelaRecolhimentos.Caption = "Recolhimentos (ISS)"
    ElseIf TipoRecolhi = "2" Then
        TelaRecolhimentos.Caption = "Recolhimentos (IRRF)"
    Else
        TelaRecolhimentos.Caption = "Recolhimentos (INSS)"
    End If
    
    CmdRecolhimento.Enabled = False
        
End Sub

Private Sub Form_Unload(Cancel As Integer)
   subManutencaoJanelasAtivas "R", "TelaConcBancaria"
   Unload Me
End Sub
